using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmMonthVsYearSalesRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();   
        public FrmMonthVsYearSalesRpt()
        {
            InitializeComponent();
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            if (CmbType.Text == "")
            {
                MessageBox.Show("SalesType Should Not be Empty", SW.strCompanyName);
                CmbType.Focus();
                return;
            }
            if (TxtYear.Text == "")
            {
                MessageBox.Show("Year Should Not be Empty", SW.strCompanyName);
                TxtYear.Focus();
                return;
            }
            if (CmbRptType.Text == "Month")
            {
                if (TxtScheduleMonth.Text == "")
                {
                    MessageBox.Show("Month Should Not be Empty", SW.strCompanyName);
                    TxtScheduleMonth.Focus();
                    return;
                }
            }
            if (CmbType.Text == "PartWise")
            {

                DataTable DtDataAcc = new DataTable();
                DataRow DRows = null;
                DataTable DtAllocateAcc = new DataTable();
                DtDataAcc.Columns.Add(new DataColumn("MainGroup", typeof(String)));

                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    if (ChkListCategory.GetItemChecked(i))
                    {
                        string str = (string)ChkListCategory.Items[i];
                        DRows = DtDataAcc.NewRow();
                        DRows["MainGroup"] = str;
                        DtDataAcc.Rows.Add(DRows);
                        DtAllocateAcc = DtDataAcc;
                    }
                    else
                    {
                        string str = (string)ChkListCategory.Items[i];
                    }
                }

                System.Data.DataTable DtData1 = new System.Data.DataTable();
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("SubGroup", typeof(string)));

                foreach (var item in checkedListBox1.CheckedItems)
                {
                    var row = (item as DataRowView).Row;
                    DRow1 = DtData1.NewRow();
                    DRow1["SubGroup"] = row["PartNo"];
                    DtData1.Rows.Add(DRow1);
                }

                C1.Win.C1FlexGrid.CellStyle cc3 = this.FlxMonthVsYearSale.Styles.Add("ColumnColor5");
                cc3.BackColor = Color.LightGreen;

                FlxMonthVsYearSale.Rows.Count = 1;
                FlxMonthVsYearSale.Cols.Count = 1;
                FlxMonthVsYearSale.Rows.Count += 1;
                FlxMonthVsYearSale.Rows.Fixed = 2;
                FlxMonthVsYearSale.Cols.Count += 3;
                FlxMonthVsYearSale.Cols.Fixed = 4;
                FlxMonthVsYearSale[0, 0] = "SL.NO";
                FlxMonthVsYearSale[1, 0] = "SL.NO";
                FlxMonthVsYearSale[0, 1] = "ITEM CODE";
                FlxMonthVsYearSale[1, 1] = "ITEM CODE";
                FlxMonthVsYearSale[0, 2] = "ITEM NAME";
                FlxMonthVsYearSale[1, 2] = "ITEM NAME";
                FlxMonthVsYearSale[0, 3] = "MONTH";
                FlxMonthVsYearSale[1, 3] = "CUSTOMER PART NO";
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.FixedOnly;
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.RestrictCols;
                DataSet DSHead = new DataSet();
                DSHead = BL.SelectMonthvsYearSales("", TxtScheduleMonth.Text, TxtYear.Text, "Month", DtAllocateAcc, DtData1);
                Double ToTalInvoiceQty = 0, TotInvValue = 0;
                if (DSHead.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i < DSHead.Tables[0].Rows.Count; i++)
                    {
                        FlxMonthVsYearSale.Cols.Count += 2;
                        FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 2] = DSHead.Tables[0].Rows[i]["Head"].ToString();
                        FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 1] = DSHead.Tables[0].Rows[i]["Head"].ToString();
                        FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 2] = "INVOICE QTY";
                        FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 1] = "INVOICE VALUE";
                    }
                }
                FlxMonthVsYearSale.Cols.Count += 2;
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.Free;
                FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 2] = "TOTAL";
                FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 2] = "INVOICE QTY";
                FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 1] = "TOTAL";
                FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 1] = "INVOICE VALUE";
                FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 2].AllowMerging = true;
                FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 1].AllowMerging = true;
                if (DSHead.Tables[1].Rows.Count > 0)
                {
                    for (int j = 0; j < DSHead.Tables[1].Rows.Count; j++)
                    {
                        FlxMonthVsYearSale.Rows.Count += 1;
                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 0] = j + 1;
                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 1] = DSHead.Tables[1].Rows[j]["PartNo"].ToString();
                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 2] = DSHead.Tables[1].Rows[j]["ItemName"].ToString();
                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 3] = DSHead.Tables[1].Rows[j]["CustomerPartNo"].ToString();
                        if (FlxMonthVsYearSale.Cols.Count > 0)
                        {
                            for (int k = 4; k < FlxMonthVsYearSale.Cols.Count; k++)
                            {
                                var Results = from Row in DSHead.Tables[2].AsEnumerable()
                                              where Row.Field<string>("PartNo") == DSHead.Tables[1].Rows[j]["PartNo"].ToString() &&
                                              Row.Field<string>("date") == Convert.ToString(FlxMonthVsYearSale[0, k])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    if (Convert.ToString(FlxMonthVsYearSale[1, k]) == "INVOICE QTY")
                                    {
                                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, k] = Found1.Rows[0]["InvQty"].ToString();
                                        ToTalInvoiceQty = ToTalInvoiceQty + Convert.ToDouble(Found1.Rows[0]["InvQty"]);
                                    }
                                    else if (Convert.ToString(FlxMonthVsYearSale[1, k]) == "INVOICE VALUE")
                                    {
                                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, k] = Found1.Rows[0]["InvValue"].ToString();
                                        TotInvValue = TotInvValue + Convert.ToDouble(Found1.Rows[0]["InvValue"]);
                                    }
                                }
                            }
                        }
                        //FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, FlxMonthVsYearSale.Cols.Count - 2] = Convert.ToString(ToTalInvoiceQty);
                       // FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, FlxMonthVsYearSale.Cols.Count - 1] = Convert.ToString(TotInvValue);
                    }
                }
                FlxMonthVsYearSale.Rows.Count += 1;

                FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 3] = "TOTAL";
                for (int i = 4; i < FlxMonthVsYearSale.Cols.Count; i++)
                {
                    Cursor.Current = Cursors.WaitCursor;
                    FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, i] = FlxMonthVsYearSale.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, FlxMonthVsYearSale.Rows.Count - 1, i);
                    FlxMonthVsYearSale.Rows[FlxMonthVsYearSale.Rows.Count - 1].Style = cc3;
                    FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 1].Style = cc3;
                    FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 2].Style = cc3;


                }
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.RestrictCols;
                FlxMonthVsYearSale.Rows[0].AllowMerging = true;
                FlxMonthVsYearSale.Rows[1].AllowMerging = true;
                FlxMonthVsYearSale.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxMonthVsYearSale.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxMonthVsYearSale.Cols[0].AllowMerging = true;
                FlxMonthVsYearSale.Cols[1].AllowMerging = true;
                FlxMonthVsYearSale.Cols[2].AllowMerging = true;
                FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 2].AllowMerging = true;
                FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 1].AllowMerging = true;
                FlxMonthVsYearSale.AutoSizeCols();
            }
            else if (CmbType.Text == "CustomerWise")
            {
                DataTable DtDataAcc = new DataTable();
                DataRow DRows = null;
                DataTable DtAllocateAcc = new DataTable();
                DtDataAcc.Columns.Add(new DataColumn("MainGroup", typeof(String)));

                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    if (ChkListCategory.GetItemChecked(i))
                    {
                        string str = (string)ChkListCategory.Items[i];
                        DRows = DtDataAcc.NewRow();
                        DRows["MainGroup"] = str;
                        DtDataAcc.Rows.Add(DRows);
                        DtAllocateAcc = DtDataAcc;
                    }
                    else
                    {
                        string str = (string)ChkListCategory.Items[i];
                    }
                }

                System.Data.DataTable DtData1 = new System.Data.DataTable();
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("SubGroup", typeof(string)));

                foreach (var item in checkedListBox1.CheckedItems)
                {
                    var row = (item as DataRowView).Row;
                    DRow1 = DtData1.NewRow();
                    DRow1["SubGroup"] = row["PartNo"];
                    DtData1.Rows.Add(DRow1);
                }

                C1.Win.C1FlexGrid.CellStyle cc3 = this.FlxMonthVsYearSale.Styles.Add("ColumnColor5");
                cc3.BackColor = Color.LightGreen;

                FlxMonthVsYearSale.Rows.Count = 1;
                FlxMonthVsYearSale.Cols.Count = 1;
                FlxMonthVsYearSale.Rows.Count += 1;
                FlxMonthVsYearSale.Rows.Fixed = 2;
                FlxMonthVsYearSale.Cols.Count += 2;
                FlxMonthVsYearSale.Cols.Fixed = 3;
                FlxMonthVsYearSale[0, 0] = "SL.NO";
                FlxMonthVsYearSale[1, 0] = "SL.NO";
                FlxMonthVsYearSale[0, 1] = "CUSTOMER CODE";
                FlxMonthVsYearSale[1, 1] = "CUSTOMER CODE";
                FlxMonthVsYearSale[0, 2] = "MONTH";
                FlxMonthVsYearSale[1, 2] = "CUSTOMER NAME";
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.FixedOnly;
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.RestrictCols;
                DataSet DSHead = new DataSet();
                DSHead = BL.SelectMonthvsYearSales("", TxtScheduleMonth.Text, TxtYear.Text, "Month", DtAllocateAcc, DtData1);
                Double ToTalInvoiceQty = 0, TotInvValue = 0;
                if (DSHead.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i < DSHead.Tables[0].Rows.Count; i++)
                    {
                        FlxMonthVsYearSale.Cols.Count += 2;
                        FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 2] = DSHead.Tables[0].Rows[i]["Head"].ToString();
                        FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 1] = DSHead.Tables[0].Rows[i]["Head"].ToString();
                        FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 2] = "INVOICE QTY";
                        FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 1] = "INVOICE VALUE";
                    }
                }
                FlxMonthVsYearSale.Cols.Count += 2;
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.Free;
                FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 2] = "TOTAL";
                FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 2] = "INVOICE QTY";
                FlxMonthVsYearSale[0, FlxMonthVsYearSale.Cols.Count - 1] = "TOTAL";
                FlxMonthVsYearSale[1, FlxMonthVsYearSale.Cols.Count - 1] = "INVOICE VALUE";
                if (DSHead.Tables[3].Rows.Count > 0)
                {
                    for (int j = 0; j < DSHead.Tables[3].Rows.Count; j++)
                    {
                        FlxMonthVsYearSale.Rows.Count += 1;
                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 0] = j + 1;
                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 1] = DSHead.Tables[3].Rows[j]["CustomerCode"].ToString();
                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 2] = DSHead.Tables[3].Rows[j]["CustomerName"].ToString();
                        if (FlxMonthVsYearSale.Cols.Count > 0)
                        {
                            for (int k = 3; k < FlxMonthVsYearSale.Cols.Count; k++)
                            {
                                var Results = from Row in DSHead.Tables[4].AsEnumerable()
                                              where Row.Field<string>("CustomerCode") == DSHead.Tables[3].Rows[j]["CustomerCode"].ToString() &&
                                              Row.Field<string>("date") == Convert.ToString(FlxMonthVsYearSale[0, k])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    if (Convert.ToString(FlxMonthVsYearSale[1, k]) == "INVOICE QTY")
                                    {
                                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, k] = Found1.Rows[0]["InvQty"].ToString();
                                        ToTalInvoiceQty = ToTalInvoiceQty + Convert.ToDouble(Found1.Rows[0]["InvQty"]);
                                    }
                                    else if (Convert.ToString(FlxMonthVsYearSale[1, k]) == "INVOICE VALUE")
                                    {
                                        FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, k] = Found1.Rows[0]["InvValue"].ToString();
                                        TotInvValue = TotInvValue + Convert.ToDouble(Found1.Rows[0]["InvValue"]);
                                    }
                                }
                            }
                        }
                        //FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, FlxMonthVsYearSale.Cols.Count - 2] = Convert.ToString(ToTalInvoiceQty);
                        //FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, FlxMonthVsYearSale.Cols.Count - 1] = Convert.ToString(TotInvValue);
                    }
                }
                FlxMonthVsYearSale.Rows.Count += 1;

                FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, 2] = "TOTAL";
                for (int i = 3; i < FlxMonthVsYearSale.Cols.Count; i++)
                {
                    Cursor.Current = Cursors.WaitCursor;
                    FlxMonthVsYearSale[FlxMonthVsYearSale.Rows.Count - 1, i] = FlxMonthVsYearSale.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, FlxMonthVsYearSale.Rows.Count - 1, i);
                    FlxMonthVsYearSale.Rows[FlxMonthVsYearSale.Rows.Count - 1].Style = cc3;
                    FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 1].Style = cc3;
                    FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 2].Style = cc3;


                }
                FlxMonthVsYearSale.AllowMerging = AllowMergingEnum.RestrictCols;
                FlxMonthVsYearSale.Rows[0].AllowMerging = true;
                FlxMonthVsYearSale.Rows[1].AllowMerging = true;
                FlxMonthVsYearSale.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxMonthVsYearSale.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxMonthVsYearSale.Cols[0].AllowMerging = true;
                FlxMonthVsYearSale.Cols[1].AllowMerging = true;
                FlxMonthVsYearSale.Cols[2].AllowMerging = true;
                FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 2].AllowMerging = true;
                FlxMonthVsYearSale.Cols[FlxMonthVsYearSale.Cols.Count - 1].AllowMerging = true;
                FlxMonthVsYearSale.AutoSizeCols();
            }


        }

        private void FrmMonthVsYearSalesRpt_Load(object sender, EventArgs e)
        {
            CategoryList();
            PartNo();
            TxtYear.Text = DateTime.Now.Year.ToString();
            string CurrentMonth = String.Format("{0:MMM}", DateTime.Now);
            TxtScheduleMonth.Text = CurrentMonth;
            ChkCategoryAll.Checked = true;
            ChkPartAll.Checked = true;
            CmbRptType.Text = "Month";
        }
        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataSet dt45 = new DataSet();
            dt45 = BL.SelectMonthvsYearSales("", "", "", "Category", new DataTable(), new DataTable());
            if (dt45.Tables[0].Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Tables[0].Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Tables[0].Rows[i]["Potype"].ToString());
                }
            }
        }
        private void PartNo()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataSet dt45 = new DataSet();
            dt45 = BL.SelectMonthvsYearSales("", "", "", "PartNo", new DataTable(), new DataTable());
            if (dt45.Tables[0].Rows.Count > 0)
            {
                checkedListBox1.DataSource = dt45.Tables[0];
                checkedListBox1.DisplayMember = "ItemName";
                checkedListBox1.ValueMember = "PartNo";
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

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkPartAll.Checked == true)
            {
                for (int i = 0; i < checkedListBox1.Items.Count; i++)
                {
                    checkedListBox1.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < checkedListBox1.Items.Count; i++)
                {
                    checkedListBox1.SetItemChecked(i, false);
                }
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            CmbType.SelectedIndex = -1;
            CategoryList();
            PartNo();
            TxtYear.Text = DateTime.Now.Year.ToString();
            string CurrentMonth = String.Format("{0:MMM}", DateTime.Now);
            TxtScheduleMonth.Text = CurrentMonth;
            ChkCategoryAll.Checked = true;
            ChkPartAll.Checked = true;
            CmbRptType.Text = "Month";
            FlxMonthVsYearSale.Rows.Count = 1;

        }

        private void button3_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxMonthVsYearSale.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void CmbRptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRptType.Text == "Month")
            {
                TxtYear.Clear();
                TxtScheduleMonth.SelectedIndex = -1;
                label10.Visible = true;
                label11.Visible = true;
                TxtScheduleMonth.Visible = true;
                TxtYear.Visible = true;
            }
            else if (CmbRptType.Text == "Year")
            {
                TxtYear.Clear();
                TxtScheduleMonth.SelectedIndex = -1;
                label10.Visible = false;
                label11.Visible = true;
                TxtScheduleMonth.Visible = false;
                TxtYear.Visible = true;
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            FlxMonthVsYearSale.Rows.Count = 1;
        }

    }
}
