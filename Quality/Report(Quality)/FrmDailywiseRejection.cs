using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmDailywiseRejection : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmDailywiseRejection()
        {
            InitializeComponent();
        }

        private void FrmDailywiseRejection_Load(object sender, EventArgs e)
        {
            DateTime now = DateTime.Now;
            DateTime startdate = new DateTime(now.Year, now.Month, 1);
            txtFromDate.Text = startdate.ToString("dd/MM/yyyy");
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
            ChktypeAll.Checked = true;
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            try
            {
               
                    this.GrdRejection.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                    DataTable Dt = new DataTable();
                    DataTable Dt1 = new DataTable();
                    DataTable Dt2 = new DataTable();
                    C1.Win.C1FlexGrid.CellStyle cc = this.GrdRejection.Styles.Add("ColumnColor");
                    cc.BackColor = Color.LightBlue;
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdRejection.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.LightCoral;
                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdRejection.Styles.Add("ColumnColor2");
                    cc2.BackColor = Color.LightGoldenrodYellow;
                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdRejection.Styles.Add("ColumnColor5");
                    cc3.BackColor = Color.LightGreen;
                    C1.Win.C1FlexGrid.CellStyle fixedColor = this.GrdRejection.Styles.Add("ColumnColor3");
                    fixedColor.BackColor = Color.LightGray;
                    C1.Win.C1FlexGrid.CellStyle fixedForeColor = this.GrdRejection.Styles.Add("ColumnColor3");
                    fixedForeColor.ForeColor = Color.Black;
                    //C1.Win.C1FlexGrid.CellStyle f = this.GrdRejection.Styles.Add("ColumnColor5");
                    //f.Font = FontStyle.Bold;
                    Cursor.Current = Cursors.WaitCursor;
                    CellStyle cs;
                    cs = GrdRejection.Styles.Add("Heading");
                    cs.Font = new Font(GrdRejection.Font, FontStyle.Bold);
                    DataTable DtDataAcc1 = new DataTable();
                    DataRow DRows1 = null;
                    string date;
                    DataTable DtAllocateAcc1 = new DataTable();
                    DtDataAcc1.Columns.Add(new DataColumn("RptType", typeof(String)));
                    DataTable date1 = new DataTable();
                    date1 = BL.Rejection("Dates", txtFromDate.Text, TxtToDate.Text, DtDataAcc1, new DataTable());
                    for (int i = 0; i < ChkListType.Items.Count; i++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        if (ChkListType.GetItemChecked(i))
                        {
                            string str1 = (string)ChkListType.Items[i];
                            DRows1 = DtDataAcc1.NewRow();
                            DRows1["RptType"] = str1;
                            DtDataAcc1.Rows.Add(DRows1);
                            DtAllocateAcc1 = DtDataAcc1;
                        }
                        else
                        {
                            string str1 = (string)ChkListType.Items[i];
                        }
                    }


                    DataTable DtData1 = new DataTable();
                    DataRow DRow1 = null;
                    DataTable DtAllocate1 = new DataTable();
                    DtData1.Columns.Add(new DataColumn("RejType", typeof(String)));

                    for (int i = 0; i < ChkListRejType.Items.Count; i++)
                    {
                        if (ChkListRejType.GetItemChecked(i))
                        {
                            string str1 = (string)ChkListRejType.Items[i];
                            DRow1 = DtData1.NewRow();
                            DRow1["RejType"] = str1;
                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;
                        }
                        else
                        {
                            string str1 = (string)ChkListRejType.Items[i];
                        }
                    }

                    GrdRejection.Cols.Count = 0;
                    GrdRejection.Rows.Count = 3;
                    GrdRejection.Rows.Fixed = 3;
                    GrdRejection.Cols.Fixed = 1;
                    int monthDays = DateTime.DaysInMonth(Convert.ToInt32(TxtYear.Text), CmbMonth.SelectedIndex + 1);
                    if (CmbRType.Text == "Month Wise")
                    {
                        GrdRejection.Cols.Add(monthDays);
                    }
                    else
                    {
                        GrdRejection.Cols.Add(date1.Rows.Count);
                    }
                    GrdRejection.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdRejection[0, 0] = "Process";
                    GrdRejection.Cols[0].Width = 150;
                    GrdRejection[1, 0] = "Process";
                    GrdRejection.Cols[0].Width = 150;
                    GrdRejection[2, 0] = "Process";
                    GrdRejection.Cols[0].Width = 150;
                    if (CmbRType.Text == "Month Wise")
                    {
                        Dt = BL.Rejection("RejectionQty", CmbMonth.Text, TxtYear.Text, DtDataAcc1, DtData1);
                        Dt1 = BL.Rejection("Operation", CmbMonth.Text, TxtYear.Text, DtDataAcc1, DtData1);
                    }
                    else
                    {
                        Dt = BL.Rejection("RejectionQtyDatewise", txtFromDate.Text, TxtToDate.Text, DtDataAcc1, DtData1);
                        Dt1 = BL.Rejection("Operationdatewise", txtFromDate.Text, TxtToDate.Text, DtDataAcc1, DtData1);
                    }
                    for (int i = 1; i < GrdRejection.Cols.Count; i++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        GrdRejection.AllowMerging = AllowMergingEnum.RestrictCols;
                        if (CmbRType.Text == "Month Wise")
                        {
                            GrdRejection[0, i] = CmbMonth.Text + '-' + SW.SWDateNow().ToString("yy");
                        }
                        else
                        {
                            DateTime fromdate = Convert.ToDateTime(txtFromDate.Text);
                            string month = fromdate.ToString("MMMM");
                        }
                        GrdRejection.Rows[0].Style = fixedColor;
                        GrdRejection.Rows[0].Style = fixedForeColor;
                    }
                    GrdRejection.Cols.Count += 2;
                    if (CmbRType.Text == "Month Wise")
                    {
                        for (int i = 1; i <= monthDays; i++)
                        {
                            Cursor.Current = Cursors.WaitCursor;
                            GrdRejection.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdRejection[1, i] = "Dates";
                            GrdRejection.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRejection[2, i] = i;
                            GrdRejection.AutoSizeCols();
                            GrdRejection.Cols[i].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        }

                    }
                    else
                    {
                        for (int i = 0; i < date1.Rows.Count; i++)
                        {
                            Cursor.Current = Cursors.WaitCursor;
                            GrdRejection.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdRejection[1, i + 1] = "Dates";
                            // GrdRejection.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRejection[2, i + 1] = date1.Rows[i]["days"].ToString();
                            GrdRejection[0, i + 1] = date1.Rows[i]["Dmonth"].ToString() + '-' + SW.SWDateNow().ToString("yy");
                            GrdRejection.AutoSizeCols();
                            GrdRejection.Cols[i + 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        }

                    }


                    int k = 0;


                    for (int y = 0; y < Dt1.Rows.Count; y++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        GrdRejection.Rows.Count = GrdRejection.Rows.Count + 1;

                        GrdRejection[GrdRejection.Rows.Count - 1, 0] = Dt1.Rows[y]["ReasonName"].ToString();
                        double dblTotal = 0;
                        GrdRejection.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdRejection.Cols[GrdRejection.Cols.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdRejection[0, GrdRejection.Cols.Count - 1] = "Total";
                        GrdRejection.Cols[GrdRejection.Cols.Count - 1].Width = 100;
                        GrdRejection[1, GrdRejection.Cols.Count - 1] = "Total";
                        GrdRejection.Cols[GrdRejection.Cols.Count - 1].Width = 100;
                        GrdRejection[2, GrdRejection.Cols.Count - 1] = "Total";
                        GrdRejection.Cols[GrdRejection.Cols.Count - 1].Width = 100;

                        if (GrdRejection.Cols.Count > 0)
                        {
                            if (CmbRType.Text == "Month Wise")
                            {
                                for (int m = 1; m < GrdRejection.Cols.Count; m++)
                                {

                                    date = Convert.ToString(GrdRejection[2, m].ToString());

                                    var Results = from Row in Dt.AsEnumerable()
                                                  where Row.Field<string>("Date") == Convert.ToString(GrdRejection[2, m].ToString()) &&
                                                  Row.Field<string>("ReasonName") == Dt1.Rows[y]["ReasonName"].ToString()
                                                  select Row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        GrdRejection[GrdRejection.Rows.Count - 1, m] = Math.Round(Convert.ToDouble(Found1.Rows[0]["RejQty"].ToString()), 0);
                                        dblTotal = dblTotal + Convert.ToDouble(Found1.Rows[0]["RejQty"]);
                                    }
                                }
                            }
                            else
                            {
                                for (int m = 1; m <= date1.Rows.Count; m++)
                                {
                                    Cursor.Current = Cursors.WaitCursor;
                                    date = Convert.ToString(GrdRejection[2, m].ToString());

                                    var Results = from Row in Dt.AsEnumerable()
                                                  where Row.Field<string>("Date") == Convert.ToString(GrdRejection[2, m].ToString()) &&
                                                  Row.Field<string>("ReasonName") == Dt1.Rows[y]["ReasonName"].ToString()
                                                  &&
                                                  Row.Field<string>("MonName") == Convert.ToString(GrdRejection[0, m].ToString()).Substring(0, Convert.ToString(GrdRejection[0, m].ToString()).Length - 3)
                                                  select Row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        GrdRejection[GrdRejection.Rows.Count - 1, m] = Math.Round(Convert.ToDouble(Found1.Rows[0]["RejQty"].ToString()), 0);
                                        dblTotal = dblTotal + Convert.ToDouble(Found1.Rows[0]["RejQty"]);
                                    }
                                }
                            }

                        }
                        GrdRejection[GrdRejection.Rows.Count - 1, GrdRejection.Cols.Count - 1] = Math.Round(dblTotal, 2);

                        //GrdRejection.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Total Qty");
                        //GrdRejection.Subtotal(AggregateEnum.Sum, 0, -1, 15, "Total Qty");
                        //GrdRejection.Subtotal(AggregateEnum.Sum, 0, -1, 16, "Total Qty");

                    }
                    GrdRejection.Rows.Count += 1;

                    GrdRejection[GrdRejection.Rows.Count - 1, 0] = "TOTAL";
                    for (int i = 1; i < GrdRejection.Cols.Count; i++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        GrdRejection[GrdRejection.Rows.Count - 1, i] = GrdRejection.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, GrdRejection.Rows.Count - 2, i);
                        GrdRejection.Rows[GrdRejection.Rows.Count - 1].Style = cc3;
                        GrdRejection.Cols[GrdRejection.Cols.Count - 1].Style = cc3;


                    }
                    GrdRejection.Rows[2].Style = fixedColor;
                    GrdRejection.Rows[2].Style = fixedForeColor;
                    //GrdRejection.Cols[3].AllowMerging = false;
                    GrdRejection.Cols[0].AllowMerging = true;
                    //GrdRejection.Cols[1].AllowMerging = true;
                    // GrdMeter.Cols[2].AllowMerging = true;
                    GrdRejection.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdRejection.Cols[GrdRejection.Cols.Count - 1].AllowMerging = true;
                    GrdRejection.Rows[0].AllowMerging = true;
                    GrdRejection.Rows[1].AllowMerging = true;
                    GrdRejection.Rows[2].AllowMerging = true;
                    GrdRejection.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRejection.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRejection.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRejection.Cols[0].Width = 150;

                    GrdRejection.AutoSizeCols();
                    Cursor.Current = Cursors.Default;
                    //GrdRejection.Rows[GrdRejection.Rows.Count - 1].Style = cs;
                    //GrdRejection.Cols[GrdRejection.Cols.Count - 1].Style = cs;
                    // GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdRejection.Rows - 1, 0, GrdRejection.Rows - 1, GrdRejection.Cols - 1, true);
                  
                
            }
            catch (Exception ex)
            {
                Cursor.Current = Cursors.Default;
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            GrdRejection.Rows.Count = 1;
            DateTime now = DateTime.Now;
            DateTime startdate = new DateTime(now.Year, now.Month, 1);
            txtFromDate.Text = startdate.ToString("dd/MM/yyyy");
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
            ChktypeAll.Checked = true;

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRejection.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void txtFromDate_TextChanged(object sender, EventArgs e)
        {
            //DTP2.MinDate = Convert.ToDateTime("01/01/1753");
            //DTP2.MaxDate = Convert.ToDateTime("31/12/9998");
            //if (TxtToDate.Text != "")
            //{
            //    TxtToDate.Text = "";
            //}
            //string k = Convert.ToDateTime(txtFromDate.Text).Month.ToString();
            //DateTime date = Convert.ToDateTime(txtFromDate.Text);
            //int year = date.Year;
            //DateTime first_date = new DateTime(year, Convert.ToInt16(k), 1);
            //string mindate = first_date.ToString("dd/MM/yyyy");
            //DTP2.MinDate = Convert.ToDateTime(mindate);
            //DateTime last_date = new DateTime(year, Convert.ToInt16(k), DateTime.DaysInMonth(Convert.ToInt16(year), Convert.ToInt16(k)));
            //DTP2.MaxDate = last_date;

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    TxtToDate.Text = "";
                }
                txtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {

                if (txtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(txtFromDate.Text), "To Date") == false)
                        {
                            txtFromDate.Text = "";
                            txtFromDate.Focus();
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (txtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {

                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbRType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRType.Text == "Month Wise")
            {
                label13.Visible = false;
                label14.Visible = false;
                txtFromDate.Visible = false;
                TxtToDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                TxtYear.Visible = true;
                label1.Visible = true;
                CmbMonth.Visible = true;
                LblYear.Visible = true;

            }
            else
            {
                label13.Visible = true;
                label14.Visible = true;
                txtFromDate.Visible = true;
                TxtToDate.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                TxtYear.Visible = false;
                label1.Visible = false;
                CmbMonth.Visible = false;
                LblYear.Visible = false;
            }

        }

        private void ChktypeAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChktypeAll.Checked == true)
            {
                for (int i = 0; i < ChkListType.Items.Count; i++)
                {
                    ChkListType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListType.Items.Count; i++)
                {
                    ChkListType.SetItemChecked(i, false);
                }
            }
        }

        private void ChkRejAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRejAll.Checked == true)
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, false);
                }
            }
        }

    }
}
