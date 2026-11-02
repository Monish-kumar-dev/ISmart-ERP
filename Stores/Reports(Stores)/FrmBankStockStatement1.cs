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
    public partial class FrmBankStockStatement1 : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        public FrmBankStockStatement1()
        {
            InitializeComponent();
        }

        public void CallSearch(String _stropt)
        {
            try
            {
                switch (_stropt)
                {

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Groupname":
                        if (TxtItemcode.Text != "")
                        {
                            SW.SWComSearch("select * from (select distinct Category from Tbl_Itemhd union all select 'WIP') as a and a.ItemCode='" + TxtItemcode.Text + "'", "Groupname", "a.Category", "", this, "where", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select * from (select distinct Category from Tbl_Itemhd union all select 'WIP') as a", "Groupname", "a.Category", "", this, "", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;
                    case "Itemcode":
                        if (Txtgroupname.Text != "")
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_Itemhd where 1=1 and Category='" + Txtgroupname.Text + "'", "Itemcode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_Itemhd where 1=1 ", "Itemcode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
                case "Itemcode":
                    TxtItemcode.Text = FrmView.listvar;
                    break;
                case "Groupname":
                    Txtgroupname.Text = FrmView.listvar;
                    break;

            }
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
            FrmV.Show(this);
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("Location");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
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
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationName_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;
        }

        private void TxtLocationName_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            FlexProcess.Rows = 1;
            Txtgroupname.Clear();
            TxtItemcode.Clear();
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }

            if (MdlAuto.BankRptUma == 3)
            {
                
                System.Data.DataTable Data = new System.Data.DataTable();
                dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "SelectData", MdlAuto.StrAccYearNew);
                ListBoxbank.DataSource = null;
                ListBoxbank.DataSource = dt;
                ListBoxbank.DisplayMember = "Category";
                Txtgroupname.Visible = false;
                label7.Visible = false;
                ListBoxbank.Visible = true;
                label5.Visible = true;
                ChkStateAll.Visible = true;
            }
          

        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            string XML1;
            //double Qty = 0;
            //Double Value = 0;
            if (TxtLocationName.Text != "")
            {


               
                if (MdlAuto.BankRptUma == 1)
                {
                    if (CmpType.Text != "")
                    {
                        if (CmpType.Text == "Both")
                        {
                            dt = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                           MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "Subcontractor")
                        {
                            dt = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "InHouse")
                        {

                            dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails", MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType", MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType", MdlAuto.StrAccYearNew);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }



                    FlexProcess.Cols = 0;
                    FlexProcess.Rows = 1;
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Cols = 7;
                    Random rnd = new Random();
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //FlexProcess.AutoSizeCols();

                    FlexProcess[0, 0] = "SI.No";
                    FlexProcess[0, 1] = "Item Code";
                    FlexProcess[0, 2] = "Customer PartNO";
                    FlexProcess[0, 3] = "Part Name";
                    FlexProcess[0, 4] = "Qty";
                    FlexProcess[0, 5] = "Rate";
                    FlexProcess[0, 6] = "Value";    

                    FlexProcess.set_ColWidth(0, 200);
                    FlexProcess.set_ColWidth(1, 200);
                    FlexProcess.set_ColWidth(2, 200);
                    FlexProcess.set_ColWidth(3, 200);
                    FlexProcess.set_ColWidth(4, 200);
                    FlexProcess.set_ColWidth(5, 200);
                    FlexProcess.set_ColWidth(6, 200);

                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlexProcess.Rows += 1;
                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                        FlexProcess[FlexProcess.Rows - 1, 0] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 1] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 2] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 3] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 4] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 5] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 1, 2, FlexProcess.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 2, FlexProcess.Cols - 1, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, Color.Red);


                        if (dt.Rows.Count > 0)
                        {
                            var Results = from Row in dt.AsEnumerable()
                                          where Row.Field<string>("Cat") == Convert.ToString(dt1.Rows[i]["Type"])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            double Qty = 0;
                            Double Value = 0;
                            if (Found1.Rows.Count > 0)
                            {

                                for (int j = 0; j < Found1.Rows.Count; j++)
                                {

                                    FlexProcess.Rows += 1;
                                    FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                                    FlexProcess[FlexProcess.Rows - 1, 1] = Found1.Rows[j]["ItemCode"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 2] = Found1.Rows[j]["CustomerPartNo"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 3] = Found1.Rows[j]["ItemName"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                                    FlexProcess[FlexProcess.Rows - 1, 4] = Found1.Rows[j]["Closing"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Rate"].ToString()), 4);
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Found1.Rows[j]["value"].ToString();
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                    Qty = Qty + Convert.ToDouble(Found1.Rows[j]["Closing"].ToString());
                                    Value = Value + Convert.ToDouble(Found1.Rows[j]["value"].ToString());
                                }
                                FlexProcess.Rows = FlexProcess.Rows + 1;
                                FlexProcess[FlexProcess.Rows - 1, 3] = "TOTAL";
                                FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(Qty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 6] = Math.Round(Value, 2);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 6, true);
                                //FlexProcess.set_Cell
                                //for (int f = 1; f < FlexProcess.Cols.Count; f++)
                                //{
                                //    Cursor.Current = Cursors.WaitCursor;
                                //    FlexProcess[FlexProcess.Rows - 1, i] = FlexProcess.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, GrdRejection.Rows.Count - 2, i);
                                //    //FlexProcess.Rows[FlexProcess.Rows - 1].Style = cc3;
                                //    //FlexProcess.Cols[FlexProcess.Cols- 1].Style = cc3;


                                //}
                                //FlexProcess[FlexProcess.Rows - 1, 5] = "TOTAL";
                                //SW.SWRowHeaderNocomp(FlexProcess);

                            }

                        }


                    }
                }


                else if (MdlAuto.BankRptUma == 3)
                {


                    System.Data.DataTable DtData1 = new System.Data.DataTable();
                    DataRow DRow1 = null;
                    DtData1.Columns.Add(new DataColumn("Category", typeof(string)));

                    foreach (var item in ListBoxbank.CheckedItems)
                    {
                        var row = (item as DataRowView).Row;
                        DRow1 = DtData1.NewRow();
                        DRow1["Category"] = row["Category"];
                        DtData1.Rows.Add(DRow1);
                    }


                    DataSet DS = new DataSet();
                    DS.Tables.Add(DtData1);
                    string XML = DS.GetXml();



                    if (CmpType.Text != "")
                    {

                        if (CmpType.Text == "Both")
                        {
                            dt = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                           MdlAuto.StrAccYearNew);
                            if (DtData1.Rows.Count > 0)
                            {
                                dt1 = DtData1.Copy();
                                //dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                //   MdlAuto.StrAccYearNew, "");
                            }
                            else
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "Subcontractor")
                        {
                            dt = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (DtData1.Rows.Count > 0)
                            {
                                dt1 = DtData1.Copy();
                                //dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                //   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "InHouse")
                        {

                            dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails", MdlAuto.StrAccYearNew);
                            if (DtData1.Rows.Count > 0)
                            {
                                //dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType", MdlAuto.StrAccYearNew, XML);
                                dt1 = DtData1.Copy();
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType", MdlAuto.StrAccYearNew);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }


                    FlexProcess.Cols = 0;
                    FlexProcess.Rows = 1;
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Cols = 7;
                    Random rnd = new Random();
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //FlexProcess.AutoSizeCols();

                    FlexProcess[0, 0] = "SI.No";
                    FlexProcess[0, 1] = "Item Code";
                    FlexProcess[0, 2] = "Customer PartNO";
                    FlexProcess[0, 3] = "Part Name";
                    FlexProcess[0, 4] = "Qty";
                    // FlexProcess[0, 5] = "Rate";
                    FlexProcess[0, 5] = "Value";

                    FlexProcess.set_ColWidth(0, 200);
                    FlexProcess.set_ColWidth(1, 200);
                    FlexProcess.set_ColWidth(2, 200);
                    FlexProcess.set_ColWidth(3, 200);
                    FlexProcess.set_ColWidth(4, 200);
                    FlexProcess.set_ColWidth(5, 200);
                    FlexProcess.set_ColWidth(6, 200);

                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlexProcess.Rows += 1;
                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                        FlexProcess[FlexProcess.Rows - 1, 0] = Convert.ToString(dt1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 1] = Convert.ToString(dt1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 2] = Convert.ToString(dt1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 3] = Convert.ToString(dt1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 4] = Convert.ToString(dt1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 5] = Convert.ToString(dt1.Rows[i]["Category"]);
                        // FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 1, 2, FlexProcess.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 2, FlexProcess.Cols - 1, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, Color.Red);


                        if (dt.Rows.Count > 0)
                        {
                            var Results = from Row in dt.AsEnumerable()
                                          where Row.Field<string>("Cat") == Convert.ToString(dt1.Rows[i]["Category"])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            double Qty = 0;
                            Double Value = 0;
                            if (Found1.Rows.Count > 0)
                            {

                                for (int j = 0; j < Found1.Rows.Count; j++)
                                {

                                    FlexProcess.Rows += 1;
                                    FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                                    FlexProcess[FlexProcess.Rows - 1, 1] = Found1.Rows[j]["ItemCode"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 2] = Found1.Rows[j]["CustomerPartNo"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 3] = Found1.Rows[j]["ItemName"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Category"]);
                                    FlexProcess[FlexProcess.Rows - 1, 4] = Found1.Rows[j]["Closing"].ToString();
                                    //FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Rate"].ToString()), 4);
                                    FlexProcess[FlexProcess.Rows - 1, 5] = Found1.Rows[j]["value"].ToString();
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 5, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                    Qty = Qty + Convert.ToDouble(Found1.Rows[j]["Closing"].ToString());
                                    Value = Value + Convert.ToDouble(Found1.Rows[j]["value"].ToString());
                                }
                                FlexProcess.Rows = FlexProcess.Rows + 1;
                                FlexProcess[FlexProcess.Rows - 1, 3] = "TOTAL";
                                FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(Qty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Value, 2);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 5, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 5, true);
                                //FlexProcess.set_ColHidden(
                                //FlexProcess.set_Cell
                                //for (int f = 1; f < FlexProcess.Cols.Count; f++)
                                //{
                                //    Cursor.Current = Cursors.WaitCursor;
                                //    FlexProcess[FlexProcess.Rows - 1, i] = FlexProcess.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, GrdRejection.Rows.Count - 2, i);
                                //    //FlexProcess.Rows[FlexProcess.Rows - 1].Style = cc3;
                                //    //FlexProcess.Cols[FlexProcess.Cols- 1].Style = cc3;


                                //}
                                //FlexProcess[FlexProcess.Rows - 1, 5] = "TOTAL";
                                //SW.SWRowHeaderNocomp(FlexProcess);

                            }

                        }


                    }
                }


                /*else if (MdlAuto.BankRptUma == 3)
                {

                    System.Data.DataTable DtData1 = new System.Data.DataTable();
                    DataRow DRow1 = null;
                    DtData1.Columns.Add(new DataColumn("Category", typeof(string)));

                    foreach (var item in ListBoxbank.CheckedItems)
                    {
                        var row = (item as DataRowView).Row;
                        DRow1 = DtData1.NewRow();
                        DRow1["Category"] = row["Category"];
                        DtData1.Rows.Add(DRow1);
                    }


                    DataSet DS = new DataSet();
                    DS.Tables.Add(DtData1);
                    string XML = DS.GetXml();



                    if (CmpType.Text != "")
                    {

                        if (CmpType.Text == "Both")
                        {
                            dt = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                           MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "Subcontractor")
                        {
                            dt = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "InHouse")
                        {

                            dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails", MdlAuto.StrAccYearNew, XML);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType", MdlAuto.StrAccYearNew, "");
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType", MdlAuto.StrAccYearNew, "");
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }


                    FlexProcess.Cols = 0;
                    FlexProcess.Rows = 1;
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Cols = 7;
                    Random rnd = new Random();
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //FlexProcess.AutoSizeCols();

                    FlexProcess[0, 0] = "SI.No";
                    FlexProcess[0, 1] = "Item Code";
                    FlexProcess[0, 2] = "Customer PartNO";
                    FlexProcess[0, 3] = "Part Name";
                    FlexProcess[0, 4] = "Qty";
                    // FlexProcess[0, 5] = "Rate";
                    FlexProcess[0, 5] = "Value";

                    FlexProcess.set_ColWidth(0, 200);
                    FlexProcess.set_ColWidth(1, 200);
                    FlexProcess.set_ColWidth(2, 200);
                    FlexProcess.set_ColWidth(3, 200);
                    FlexProcess.set_ColWidth(4, 200);
                    FlexProcess.set_ColWidth(5, 200);
                    FlexProcess.set_ColWidth(6, 200);

                    for (int i = 0; i < DtData1.Rows.Count; i++)
                    {
                        FlexProcess.Rows += 1;
                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                        FlexProcess[FlexProcess.Rows - 1, 0] = Convert.ToString(DtData1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 1] = Convert.ToString(DtData1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 2] = Convert.ToString(DtData1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 3] = Convert.ToString(DtData1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 4] = Convert.ToString(DtData1.Rows[i]["Category"]);
                        FlexProcess[FlexProcess.Rows - 1, 5] = Convert.ToString(DtData1.Rows[i]["Category"]);
                        // FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 1, 2, FlexProcess.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 2, FlexProcess.Cols - 1, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, Color.Red);


                        if (dt.Rows.Count > 0)
                        {
                            var Results = from Row in dt.AsEnumerable()
                                          where Row.Field<string>("Cat") == Convert.ToString(DtData1.Rows[i]["Category"]) 
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            double Qty = 0;
                            Double Value = 0;
                            if (Found1.Rows.Count > 0)
                            {

                                for (int j = 0; j < Found1.Rows.Count; j++)
                                {

                                    FlexProcess.Rows += 1;
                                    FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                                    FlexProcess[FlexProcess.Rows - 1, 1] = Found1.Rows[j]["ItemCode"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 2] = Found1.Rows[j]["CustomerPartNo"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 3] = Found1.Rows[j]["ItemName"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(DtData1.Rows[i]["Category"]);
                                    FlexProcess[FlexProcess.Rows - 1, 4] = Found1.Rows[j]["Closing"].ToString();
                                    //FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Rate"].ToString()), 4);
                                    FlexProcess[FlexProcess.Rows - 1, 5] = Found1.Rows[j]["value"].ToString();
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 5, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                    Qty = Qty + Convert.ToDouble(Found1.Rows[j]["Closing"].ToString());
                                    Value = Value + Convert.ToDouble(Found1.Rows[j]["value"].ToString());
                                }
                                FlexProcess.Rows = FlexProcess.Rows + 1;
                                FlexProcess[FlexProcess.Rows - 1, 3] = "TOTAL";
                                FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(Qty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Value, 2);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 5, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 5, true);
                                //FlexProcess.set_ColHidden(
                                //FlexProcess.set_Cell
                                //for (int f = 1; f < FlexProcess.Cols.Count; f++)
                                //{
                                //    Cursor.Current = Cursors.WaitCursor;
                                //    FlexProcess[FlexProcess.Rows - 1, i] = FlexProcess.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, GrdRejection.Rows.Count - 2, i);
                                //    //FlexProcess.Rows[FlexProcess.Rows - 1].Style = cc3;
                                //    //FlexProcess.Cols[FlexProcess.Cols- 1].Style = cc3;


                                //}
                                //FlexProcess[FlexProcess.Rows - 1, 5] = "TOTAL";
                                //SW.SWRowHeaderNocomp(FlexProcess);

                            }

                        }


                    }
                }*/
                else if (MdlAuto.BankRptUma == 2)
                {
                    if (CmpType.Text != "")
                    {
                        if (CmpType.Text == "Both")
                        {
                            dt = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                           MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "Subcontractor")
                        {
                            dt = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "InHouse")
                        {

                            dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails", MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType", MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType", MdlAuto.StrAccYearNew);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }



                    FlexProcess.Cols = 0;
                    FlexProcess.Rows = 1;
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Cols = 7;
                    Random rnd = new Random();
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //FlexProcess.AutoSizeCols();

                    FlexProcess[0, 0] = "SI.No";
                    FlexProcess[0, 1] = "Item Code";
                    FlexProcess[0, 2] = "Customer PartNO";
                    FlexProcess[0, 3] = "Part Name";
                    FlexProcess[0, 4] = "Qty";
                    FlexProcess[0, 5] = "Rate";
                    FlexProcess[0, 6] = "Value";

                    FlexProcess.set_ColWidth(0, 200);
                    FlexProcess.set_ColWidth(1, 200);
                    FlexProcess.set_ColWidth(2, 200);
                    FlexProcess.set_ColWidth(3, 200);
                    FlexProcess.set_ColWidth(4, 200);
                    FlexProcess.set_ColWidth(5, 200);
                    FlexProcess.set_ColWidth(6, 200);

                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlexProcess.Rows += 1;
                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                        FlexProcess[FlexProcess.Rows - 1, 0] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 1] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 2] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 3] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 4] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 5] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 1, 2, FlexProcess.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        //FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 2, FlexProcess.Cols - 1, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, Color.Red);


                        if (dt.Rows.Count > 0)
                        {
                            var Results = from Row in dt.AsEnumerable()
                                          where Row.Field<string>("Cat") == Convert.ToString(dt1.Rows[i]["Type"])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            double Qty = 0;
                            Double Value = 0;
                            if (Found1.Rows.Count > 0)
                            {

                                for (int j = 0; j < Found1.Rows.Count; j++)
                                {

                                    FlexProcess.Rows += 1;
                                    FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                                    FlexProcess[FlexProcess.Rows - 1, 1] = Found1.Rows[j]["ItemCode"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 2] = Found1.Rows[j]["CustomerPartNo"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 3] = Found1.Rows[j]["ItemName"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                                    FlexProcess[FlexProcess.Rows - 1, 4] = Found1.Rows[j]["Closing"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Rate"].ToString()), 4);
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Found1.Rows[j]["value"].ToString();
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                    Qty = Qty + Convert.ToDouble(Found1.Rows[j]["Closing"].ToString());
                                    Value = Value + Convert.ToDouble(Found1.Rows[j]["value"].ToString());
                                }
                                FlexProcess.Rows = FlexProcess.Rows + 1;
                                FlexProcess[FlexProcess.Rows - 1, 3] = "TOTAL";
                                FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(Qty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 6] = Math.Round(Value, 2);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 6, true);
                                //FlexProcess.set_Cell
                                //for (int f = 1; f < FlexProcess.Cols.Count; f++)
                                //{
                                //    Cursor.Current = Cursors.WaitCursor;
                                //    FlexProcess[FlexProcess.Rows - 1, i] = FlexProcess.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, GrdRejection.Rows.Count - 2, i);
                                //    //FlexProcess.Rows[FlexProcess.Rows - 1].Style = cc3;
                                //    //FlexProcess.Cols[FlexProcess.Cols- 1].Style = cc3;


                                //}
                                //FlexProcess[FlexProcess.Rows - 1, 5] = "TOTAL";
                                //SW.SWRowHeaderNocomp(FlexProcess);

                            }

                        }


                    }
                }


                if (MdlAuto.BankRptUma == 4)
                {
                    if (CmpType.Text != "")
                    {
                        if (CmpType.Text == "Both")
                        {
                            dt = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                           MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "Subcontractor")
                        {
                            dt = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "InHouse")
                        {

                            dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails", MdlAuto.StrAccYearNew);

                            DataTable dt4 = BL.SelectStockStatement("", "", TxtFrom.Text, TxtTo.Text, "SelectUom", dt);

                            /*DataTable dtuom = new DataTable();
                            DataRow DRow;
                            dtuom.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                DRow = dtuom.NewRow();
                                DRow["ItemCode"] = Convert.ToString(dt.Rows[i]["ItemCode"].ToString());
                                dtuom.Rows.Add(DRow);
                            }*/


                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",  MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType", MdlAuto.StrAccYearNew);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }



                    FlexProcess.Cols = 0;
                    FlexProcess.Rows = 1;
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Cols = 8;
                    Random rnd = new Random();
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    FlexProcess[0, 0] = "SI.No";
                    FlexProcess[0, 1] = "Item Code";
                    FlexProcess[0, 2] = "Customer PartNO";
                    FlexProcess[0, 3] = "Part Name";
                    FlexProcess[0, 4] = "Qty";
                    FlexProcess[0, 5] = "Conversion Qty";
                    FlexProcess[0, 6] = "Rate";
                    FlexProcess[0, 7] = "Value";

                    FlexProcess.set_ColWidth(0, 200);
                    FlexProcess.set_ColWidth(1, 200);
                    FlexProcess.set_ColWidth(2, 200);
                    FlexProcess.set_ColWidth(3, 200);
                    FlexProcess.set_ColWidth(4, 200);
                    FlexProcess.set_ColWidth(5, 200);
                    FlexProcess.set_ColWidth(6, 200);
                    FlexProcess.set_ColWidth(7, 200);

                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlexProcess.Rows += 1;
                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                        FlexProcess[FlexProcess.Rows - 1, 0] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 1] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 2] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 3] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 4] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 5] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 7] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, Color.Red);


                        if (dt.Rows.Count > 0)
                        {
                            var Results = from Row in dt.AsEnumerable()
                                          where Row.Field<string>("Cat") == Convert.ToString(dt1.Rows[i]["Type"])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            double Qty = 0;
                            double ConversionQty = 0;
                            Double Value = 0;
                            if (Found1.Rows.Count > 0)
                            {

                                for (int j = 0; j < Found1.Rows.Count; j++)
                                {

                                    FlexProcess.Rows += 1;
                                    FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                                    FlexProcess[FlexProcess.Rows - 1, 1] = Found1.Rows[j]["ItemCode"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 2] = Found1.Rows[j]["CustomerPartNo"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 3] = Found1.Rows[j]["ItemName"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 7] = Convert.ToString(dt1.Rows[i]["Type"]);
                                    FlexProcess[FlexProcess.Rows - 1, 4] = Found1.Rows[j]["Closing"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 5] = Found1.Rows[j]["ConversionQty"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Rate"].ToString()), 4);
                                   // FlexProcess[FlexProcess.Rows - 1, 6] = Found1.Rows[j]["value"].ToString();

                                    if ((Found1.Rows[j]["uom"].ToString()) == Found1.Rows[j]["PurchaseUom"].ToString())
                                    {
                                        FlexProcess[FlexProcess.Rows - 1, 7] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Value"].ToString()), 4);
                                    }
                                    else
                                    {
                                        FlexProcess[FlexProcess.Rows - 1, 7] = (Convert.ToDouble(Found1.Rows[j]["Rate"])) * Convert.ToDouble(Found1.Rows[j]["ConversionQty"]);
                                    }


                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                    Qty = Qty + Convert.ToDouble(Found1.Rows[j]["Closing"].ToString());
                                    ConversionQty = ConversionQty + Convert.ToDouble(Found1.Rows[j]["ConversionQty"].ToString());
                                    Value = Value + Convert.ToDouble(Found1.Rows[j]["value"].ToString());
 
                                }
                                FlexProcess.Rows = FlexProcess.Rows + 1;
                                FlexProcess[FlexProcess.Rows - 1, 3] = "TOTAL";
                                FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(Qty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(ConversionQty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 7] = Math.Round(Value, 2);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 6, true);
                           
                            }

                        }


                    }
                }

                if (MdlAuto.BankRptUma == 5)
                {
                    if (CmpType.Text != "")
                    {
                        if (CmpType.Text == "Both")
                        {
                            dt = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                           MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatement(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "Subcontractor")
                        {
                            dt = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "InHouse")
                        {

                            dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails", MdlAuto.StrAccYearNew);

                            DataTable dt4 = BL.SelectStockStatement("", "", TxtFrom.Text, TxtTo.Text, "SelectUom", dt);

                            /*DataTable dtuom = new DataTable();
                            DataRow DRow;
                            dtuom.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                DRow = dtuom.NewRow();
                                DRow["ItemCode"] = Convert.ToString(dt.Rows[i]["ItemCode"].ToString());
                                dtuom.Rows.Add(DRow);
                            }*/


                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType", MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType", MdlAuto.StrAccYearNew);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }



                    FlexProcess.Cols = 0;
                    FlexProcess.Rows = 1;
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexProcess.Cols = 8;
                    Random rnd = new Random();
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    FlexProcess[0, 0] = "SI.No";
                    FlexProcess[0, 1] = "Item Code";
                    FlexProcess[0, 2] = "Customer PartNO";
                    FlexProcess[0, 3] = "Part Name";
                    FlexProcess[0, 4] = "Qty";
                    FlexProcess[0, 5] = "Conversion Qty";
                    FlexProcess[0, 6] = "Rate";
                    FlexProcess[0, 7] = "Value";

                    FlexProcess.set_ColWidth(0, 200);
                    FlexProcess.set_ColWidth(1, 200);
                    FlexProcess.set_ColWidth(2, 200);
                    FlexProcess.set_ColWidth(3, 200);
                    FlexProcess.set_ColWidth(4, 200);
                    FlexProcess.set_ColWidth(5, 200);
                    FlexProcess.set_ColWidth(6, 200);
                    FlexProcess.set_ColWidth(7, 200);

                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlexProcess.Rows += 1;
                        FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                        FlexProcess.set_MergeRow(FlexProcess.Rows - 1, true);
                        FlexProcess[FlexProcess.Rows - 1, 0] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 1] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 2] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 3] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 4] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 5] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 6] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess[FlexProcess.Rows - 1, 7] = Convert.ToString(dt1.Rows[i]["Type"]);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, Color.Red);


                        if (dt.Rows.Count > 0)
                        {
                            var Results = from Row in dt.AsEnumerable()
                                          where Row.Field<string>("Cat") == Convert.ToString(dt1.Rows[i]["Type"])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            double Qty = 0;
                            double ConversionQty = 0;
                            Double Value = 0;
                            if (Found1.Rows.Count > 0)
                            {

                                for (int j = 0; j < Found1.Rows.Count; j++)
                                {

                                    FlexProcess.Rows += 1;
                                    FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                                    FlexProcess[FlexProcess.Rows - 1, 1] = Found1.Rows[j]["ItemCode"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 2] = Found1.Rows[j]["CustomerPartNo"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 3] = Found1.Rows[j]["ItemName"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 7] = Convert.ToString(dt1.Rows[i]["Type"]);
                                    FlexProcess[FlexProcess.Rows - 1, 4] = Found1.Rows[j]["Closing"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 5] = Found1.Rows[j]["ConversionQty"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 6] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Rate"].ToString()), 4);
                                    // FlexProcess[FlexProcess.Rows - 1, 6] = Found1.Rows[j]["value"].ToString();

                                    if ((Found1.Rows[j]["uom"].ToString()) == Found1.Rows[j]["PurchaseUom"].ToString())
                                    {
                                        FlexProcess[FlexProcess.Rows - 1, 7] = Math.Round(Convert.ToDouble(Found1.Rows[j]["Value"].ToString()), 4);
                                    }
                                    else
                                    {
                                        FlexProcess[FlexProcess.Rows - 1, 7] = Found1.Rows[j]["ConversionRate"].ToString();
                                    }


                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                    Qty = Qty + Convert.ToDouble(Found1.Rows[j]["Closing"].ToString());
                                    ConversionQty = ConversionQty + Convert.ToDouble(Found1.Rows[j]["ConversionQty"].ToString());
                                    Value = Value + Convert.ToDouble(Found1.Rows[j]["value"].ToString());

                                }
                                FlexProcess.Rows = FlexProcess.Rows + 1;
                                FlexProcess[FlexProcess.Rows - 1, 3] = "TOTAL";
                                FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(Qty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(ConversionQty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 7] = Math.Round(Value, 2);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 6, true);

                            }

                        }


                    }
                }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
         // FlexProcess.AutoSizeCols();



           
        }

        private void FrmBankStockStatement1_Load(object sender, EventArgs e)
        {
            DateTime now = DateTime.Now;
            DateTime startdate = new DateTime(now.Year, now.Month, 1);
            TxtFrom.Text = startdate.ToString("dd/MM/yyyy");
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            if (MdlAuto.BankRptUma == 3)
            {
                System.Data.DataTable Data = new System.Data.DataTable();
                dt = BL.BankStockStatementInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "SelectData", MdlAuto.StrAccYearNew);
                ListBoxbank.DataSource = dt;
                ListBoxbank.DisplayMember = "Category";
                Txtgroupname.Visible = false;
                label7.Visible = false;
                ListBoxbank.Visible = true;
                label5.Visible = true;
                ChkStateAll.Visible = true;
            }


        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {

                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {

                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtgroupname_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
                CallSearch("Groupname");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void Txtgroupname_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("Groupname");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            
        }

        private void Txtgroupname_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    CallSearch("Groupname");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void TxtItemcode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
                CallSearch("Itemcode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void TxtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationName.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("Itemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void TxtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationName.Text != "")
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    CallSearch("Itemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankStockvalue");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        //if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtFrom.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void ChkStateAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkStateAll.Checked == true)
            {
                for (int i = 0; i < ListBoxbank.Items.Count; i++)
                {
                    ListBoxbank.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ListBoxbank.Items.Count; i++)
                {
                    ListBoxbank.SetItemChecked(i, false);
                }
            }
        }
    }
}
