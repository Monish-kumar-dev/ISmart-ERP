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
    public partial class FrmProcessDayWiseMIS : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction;
        SqlConnection con;
        DataTable dt = new DataTable();
        public FrmProcessDayWiseMIS()
        {
            InitializeComponent();
        }

        private void FrmProcessDayWiseMIS_Load(object sender, EventArgs e)
        {
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //System.Data.DataTable Data = new System.Data.DataTable();
            //Data = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", "", "OperationName", "", "");
            //ChkListCategory.DataSource = Data;
            //ChkListCategory.DisplayMember = "OperationName";
            //ChkListCategory.ValueMember = "OperationName";
            //ChkCategoryAll.Checked = true;
        }

        private void FlexAdjuster_Click(object sender, EventArgs e)
        {

        }

        private void BtnShow_Click(object sender, EventArgs e)
        {

        }
        private void button2_Click(object sender, EventArgs e)
        {
            DataTable shift = new DataTable();
            DataTable Item = new DataTable();
            DataTable Qty = new DataTable();
            if (cmbType.Text != "")
            {
                if (cmbType.Text == "PROCESS WISE")
                {
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Rows = 1;
                    FlexProcess.Cols = 1;
                    FlexProcess.Rows += 2;
                    FlexProcess.FixedRows = 3;
                    FlexProcess.Cols += 3;
                    FlexProcess[1, 0] = "ITEM CODE";
                    FlexProcess[2, 0] = "ITEM CODE";
                    FlexProcess[1, 1] = "ITEM NAME";
                    FlexProcess[2, 1] = "ITEM NAME";
                    FlexProcess[1, 2] = "CUSTOMER PARTNO";
                    FlexProcess[2, 2] = "CUSTOMER PARTNO";
                    FlexProcess[1, 3] = "MODEL NAME";
                    FlexProcess[2, 3] = "MODEL NAME";

                    //System.Data.DataTable DtData = new System.Data.DataTable();
                    //DataRow DRow = null;
                    //DtData.Columns.Add(new DataColumn("MainGroup", typeof(string)));

                    //foreach (var item in ChkListCategory.CheckedItems)
                    //{
                    //    var row = (item as DataRowView).Row;
                    //    DRow = DtData.NewRow();
                    //    DRow["MainGroup"] = row["MainGroup"];
                    //    DtData.Rows.Add(DRow);
                    //}
                    //DataSet DS = new DataSet();
                    //DS.Tables.Add(DtData);
                    //string XML = DS.GetXml();


                    int ColCount = 0;
                    if (TxtItemcode.Text != "")
                    {

                        Item = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", TxtItemcode.Text, "ItemCode", "", "");
                        Qty = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", TxtItemcode.Text, "Value", "", "");
                        dt = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", TxtItemcode.Text, "Date", "", "");
                        shift = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", TxtItemcode.Text, "Shift", "", "");
                    }
                    else
                    {
                        MessageBox.Show("Process should not be empty", SW.strCompanyName);
                        TxtItemcode.Focus();
                        return;
                    }
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        for (int j = 0; j < shift.Rows.Count; j++)
                        {
                            FlexProcess.Cols += 1;
                            FlexProcess[1, FlexProcess.Cols - 1] = Convert.ToDateTime(dt.Rows[i]["dates"]).ToString("dd/MM/yyyy");
                            FlexProcess[2, FlexProcess.Cols - 1] = shift.Rows[j]["shift"].ToString();
                            FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        }
                    }
                    ColCount = FlexProcess.Cols;
                    for (int i = 0; i < Item.Rows.Count; i++)
                    {
                        FlexProcess.Rows += 1;
                        FlexProcess[FlexProcess.Rows - 1, 0] = Item.Rows[i]["PartNo"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 1] = Item.Rows[i]["ItemName"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 2] = Item.Rows[i]["CustomerPartNo"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 3] = Item.Rows[i]["SalesModel"].ToString();
                        if (ColCount > 0)
                        {
                            for (int j = 4; j <= ColCount - 1; j++)
                            {
                                if (Item.Rows[i]["PartNo"].ToString() != "TOTAL")
                                {
                                    var Results = from row in Qty.AsEnumerable()
                                                  where ((row.Field<DateTime>("ProductionDate") == Convert.ToDateTime(FlexProcess[1, j].ToString())) &&
                                                      (row.Field<string>("PartNo") == Item.Rows[i]["PartNo"].ToString()) && (row.Field<string>("Shift") == Convert.ToString(FlexProcess[2, j].ToString())))
                                                  select row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        FlexProcess[FlexProcess.Rows - 1, j] = Math.Round(Convert.ToDouble(Found1.Rows[0]["PrdQty"].ToString()));
                                    }
                                }
                                else
                                {
                                    var Results = from row in Qty.AsEnumerable()
                                                  where ((row.Field<DateTime>("ProductionDate") == Convert.ToDateTime(FlexProcess[1, j].ToString())) &&
                                                      (row.Field<string>("PartNo") == Item.Rows[i]["PartNo"].ToString()))
                                                  select row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        FlexProcess[FlexProcess.Rows - 1, j] = Math.Round(Convert.ToDouble(Found1.Rows[0]["PrdQty"].ToString()));
                                    }
                                }
                            }
                        }
                    }
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 1, 0, 1, FlexProcess.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexProcess.Cols - 1, "PROCESS NAME : " + (TxtItemcode.Text.ToUpper()));
                    FlexProcess.set_MergeRow(0, true);
                    FlexProcess.set_MergeRow(1, true);
                    FlexProcess.set_MergeRow(2, true);
                    FlexProcess.set_MergeCol(0, true);
                    FlexProcess.set_MergeCol(1, true);
                    FlexProcess.set_MergeCol(2, true);
                    FlexProcess.set_MergeCol(3, true);
                    FlexProcess.CellAlignment = C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter;
                    FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                    //FlexProcess.Rows += 1;

                    //FlexProcess[FlexProcess.Rows - 1, 0] = "SHIFT TOTAL";
                    //for (int i = 4; i < FlexProcess.Cols; i++)
                    //{
                    //    Cursor.Current = Cursors.WaitCursor;
                    //    FlexProcess[FlexProcess.Rows - 1, i] = FlexProcess.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, FlexProcess.Rows - 2, i);
                    //}
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, FlexProcess.Cols - 1, Color.GreenYellow);
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, FlexProcess.Cols - 1, true);
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexProcess.Rows - 2, 0, FlexProcess.Rows - 2, FlexProcess.Cols - 1, Color.Red);
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 2, 0, FlexProcess.Rows - 2, FlexProcess.Cols - 1, true);
                    //for (int i = 4; i < FlexProcess.Cols; i++)
                    //{
                    //}
                }
                else
                {
                    
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Rows = 1;
                    FlexProcess.Cols = 1;
                    FlexProcess.Rows += 1;
                    FlexProcess.FixedRows = 2;
                    FlexProcess[0, 0] = "PROCESS";
                    FlexProcess[1, 0] = "PROCESS";
                    int ColCount = 0;
                    dt = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", "", "Date", "", "");
                    shift = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", "", "Shift", "", "");
                    Item = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", "", "OperationName", "", "");
                    Qty = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", "", "ProcessValue", "", "");
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        for (int j = 0; j < shift.Rows.Count; j++)
                        {
                            FlexProcess.Cols += 1;
                            FlexProcess[0, FlexProcess.Cols - 1] = Convert.ToDateTime(dt.Rows[i]["dates"]).ToString("dd/MM/yyyy");
                            FlexProcess[1, FlexProcess.Cols - 1] = shift.Rows[j]["shift"].ToString();
                            FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        }
                    }
                    FlexProcess.Cols += 1;
                    ColCount = FlexProcess.Cols;
                    for (int i = 0; i < Item.Rows.Count; i++)
                    {
                        double dblTotal = 0;
                        FlexProcess.Rows += 1;
                        FlexProcess[FlexProcess.Rows - 1, 0] = Item.Rows[i]["OperationName"].ToString();
                        if (ColCount > 0)
                        {
                            for (int j = 1; j <= ColCount - 2; j++)
                            {

                                var Results = from row in Qty.AsEnumerable()
                                              where ((row.Field<DateTime>("ProductionDate") == Convert.ToDateTime(FlexProcess[0, j].ToString())) &&
                                                  (row.Field<string>("OperationName") == Item.Rows[i]["OperationName"].ToString()) && (row.Field<string>("Shift") == Convert.ToString(FlexProcess[1, j].ToString())))
                                              select row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlexProcess[FlexProcess.Rows - 1, j] = Math.Round(Convert.ToDouble(Found1.Rows[0]["PrdQty"].ToString()));
                                    dblTotal = dblTotal + Convert.ToDouble(Found1.Rows[0]["PrdQty"]);
                                    FlexProcess[FlexProcess.Rows - 1, FlexProcess.Cols - 1] = Math.Round(Convert.ToDouble(dblTotal));
                                }
                            }
                        }
                    }
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                
                    FlexProcess[0, FlexProcess.Cols - 1] = "TOTAL";
                    FlexProcess[1, FlexProcess.Cols - 1] = "TOTAL";
                  
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 1, 0, 1, FlexProcess.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //  FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexProcess.Cols - 1, "PROCESS NAME : " + (TxtItemcode.Text.ToUpper()));
                    FlexProcess.set_MergeRow(0, true);
                    FlexProcess.set_MergeRow(1, true);
                    FlexProcess.set_MergeRow(2, true);
                    FlexProcess.set_MergeCol(0, true);
                    FlexProcess.set_MergeCol(1, true);
                    FlexProcess.set_MergeCol(2, true);
                    FlexProcess.set_MergeCol(3, true);
                    FlexProcess.set_MergeCol(FlexProcess.Cols - 1, true);
                    FlexProcess.CellAlignment = C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter;
                }
            }
            else
            {
                MessageBox.Show("Type should not be empty", SW.strCompanyName);
                cmbType.Focus();
                return;
            }
            FlexProcess.AutoSizeCols();
            FlexProcess.AllowSorting = AllowSortingEnum.None;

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
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Process":
                        SW.SWComSearch("ProcessDaywiseCallsearch", "OperationCode", "Process", "", "","", "","", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Process":
                        TxtItemcode.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            System.Data.DataTable Data = new System.Data.DataTable();
            Data = BL.SelectProcessDaywise(DTP1.Text, DTP2.Text, "", "", "", "OperationName", "", "");
            ChkListCategory.DataSource = Data;
            ChkListCategory.DisplayMember = "OperationName";
            ChkListCategory.ValueMember = "OperationName";
            ChkCategoryAll.Checked = true;
            FlexProcess.Rows = 1;
            
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexProcess.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexProcess.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void TxtItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Process");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProcessDayWise");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Process");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProcessDayWise");
                    FrmV.Show(this);
                    e.Handled = true;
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

        private void TxtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Process");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProcessDayWise");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_Enter(object sender, EventArgs e)
        {
            LblF1Help.Visible = true;
        }

        private void TxtItemcode_Leave(object sender, EventArgs e)
        {
            LblF1Help.Visible = false;
        }

        private void cmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbType.Text == "PROCESS WISE")
            {
                LblS1.Visible = true;
                LblScCode.Visible = true;
                TxtItemcode.Visible = true;
                LblF1Help.Visible = true;
            }
            else
            {
                LblS1.Visible = false;
                LblScCode.Visible = false;
                TxtItemcode.Visible = false;
                LblF1Help.Visible = false;
            }
        }
    
    }
}
