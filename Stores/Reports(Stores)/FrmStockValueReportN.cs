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
    public partial class FrmStockValueReportN : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable RMCOST = new DataTable();
        String RmCost, ProcessCost, InvQty, TotalCostN= ""; Double RmCostD, ProcessCostD, TotalCost, InvQtyD, TotalCostND = 0;  
        public FrmStockValueReportN()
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
                            SW.SWComSearch("select distinct Category from Tbl_Itemhd where 1=1 and ItemCode='" + TxtItemcode.Text + "'", "Groupname", "Category", "", this, "where", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct Category from Tbl_Itemhd ", "Groupname", "Category", "", this, "", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;
                    case "Itemcode":
                        if (Txtgroupname.Text == "Finished Goods" || Txtgroupname.Text == "Component" || Txtgroupname.Text == "Sub Assembly")
                        {
                            SW.SWComSearch("Select distinct b.RetItemCode,b.RetItemName From Tbl_FlowprocessHd A,Tbl_FlowProcessDt B,Tbl_Itemhd C Where a.ItemCode=b.ItemCode and C.ItemCode=a.ItemCode and c.Category='" + Txtgroupname.Text + "'", "Itemcode", "b.RetItemCode", "b.RetItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct c.ItemCode,c.ItemName From Tbl_Itemhd C Where  c.Category='" + Txtgroupname.Text + "'", "Itemcode", "c.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        //else
                        //{
                        //    SW.SWComSearch("Select distinct b.RetItemCode,b.RetItemName From Tbl_FlowprocessHd A,Tbl_FlowProcessDt B,Tbl_Itemhd C Where a.ItemCode=b.ItemCode and C.ItemCode=a.ItemCode", "Itemcode", "b.RetItemCode", "b.RetItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}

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
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
            FrmV.Show(this);
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("Location");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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
            if (TxtLocationName.Text != "")
            {
                   if (CmpType.Text != "")
                    {
                        if (CmpType.Text == "Both")
                        {
                            dt = BL.SelectStockValueReport(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                           MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.SelectStockValueReport(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.SelectStockValueReport(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "Subcontractor")
                        {
                            dt = BL.SelectStockValueReportSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.SelectStockValueReportSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.SelectStockValueReportSubcont(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        else if (CmpType.Text == "InHouse")
                        {

                            dt = BL.SelectStockValueReportInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "", Txtgroupname.Text, "StockDetails",
                          MdlAuto.StrAccYearNew);
                            if (Txtgroupname.Text != "")
                            {
                                dt1 = BL.SelectStockValueReportInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Txtgroupname.Text, "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                            else
                            {
                                dt1 = BL.SelectStockValueReportInhouse(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "StockType",
                                   MdlAuto.StrAccYearNew);
                            }
                        }
                        if (Txtgroupname.Text == "Finished Goods" || Txtgroupname.Text == "Component" || Txtgroupname.Text == "Sub Assembly")
                        {
                            String MainItemCode = "";
                            MainItemCode = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", TxtItemcode.Text);
                            RMCOST = BL.SelectTunOverCostinGReportN(TxtLocationCode.Text, MainItemCode, "", "", TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "FlowRocess", "", "", "", "", "");
                            
                        }
                        else
                        {
                            String MainItemCode = "";
                            MainItemCode = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", TxtItemcode.Text);
                            RMCOST = BL.SelectTunOverCostinGReportN(TxtLocationCode.Text, MainItemCode, "", "", TxtFrom.Text, TxtTo.Text, TxtItemcode.Text, "RawMaterial", "", "", "", "", "");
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
                    FlexProcess[0, 2] = "Customer PartNo";
                    FlexProcess[0, 3] = "Part Name";
                    FlexProcess[0, 4] = "Qty";
                    FlexProcess[0, 5] = "Material Cost";
                    FlexProcess[0, 6] = "Process Cost";
                    FlexProcess[0, 7] = "Rate";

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
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, true);
                        FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 5, Color.Green);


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
                            Double TotalC = 0;
                            Double InvValue = 0;
                            if (Found1.Rows.Count > 0)
                            {

                                for (int j = 0; j < Found1.Rows.Count; j++)
                                {

                                    FlexProcess.Rows += 1;
                                    FlexProcess[FlexProcess.Rows - 1, 0] = j + 1;
                                    FlexProcess[FlexProcess.Rows - 1, 1] = Found1.Rows[j]["ItemCode"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 2] = Found1.Rows[j]["CustomerPartNo"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 3] = Found1.Rows[j]["ItemName"].ToString();
                                    FlexProcess[FlexProcess.Rows - 1, 4] = Found1.Rows[j]["Closing"].ToString();
                                    if (Txtgroupname.Text == "Finished Goods" || Txtgroupname.Text == "Component" || Txtgroupname.Text == "Sub Assembly")
                                    {

                                        if (RMCOST.Rows.Count > 0)
                                        {
                                            var ResultsS = from Row in RMCOST.AsEnumerable()
                                                           where Row.Field<string>("RetItemCode") == Found1.Rows[j]["ItemCode"].ToString()
                                                           select Row;
                                            DataTable Found1N = new DataTable();
                                            if (ResultsS.Any())
                                            {
                                                Found1N = ResultsS.CopyToDataTable();
                                            }
                                            if (Found1N.Rows.Count > 0)
                                            {
                                                for (int j1 = 0; j1 < Found1N.Rows.Count; j1++)
                                                {

                                                    RmCost = Found1N.Rows[j1]["RMCOSTVALUE"].ToString();
                                                    ProcessCost = Found1N.Rows[j1]["ProcessCost"].ToString();
                                                    InvQty = Found1.Rows[j]["Closing"].ToString();
                                                    if (!String.IsNullOrEmpty(RmCost))
                                                    {
                                                        RmCostD = Convert.ToDouble(RmCost);
                                                    }
                                                    else
                                                    {
                                                        RmCostD = 0;
                                                    }
                                                    if (!String.IsNullOrEmpty(ProcessCost))
                                                    {
                                                        ProcessCostD = Convert.ToDouble(ProcessCost);
                                                    }
                                                    else
                                                    {
                                                        ProcessCostD = 0;
                                                    }
                                                    if (!String.IsNullOrEmpty(InvQty))
                                                    {
                                                        InvQtyD = Convert.ToDouble(InvQty);
                                                    }
                                                    else
                                                    {
                                                        InvQtyD = 0;
                                                    }
                                                    TotalCost = (RmCostD + ProcessCostD) * InvQtyD;
                                                    FlexProcess[FlexProcess.Rows - 1, 5] = Found1N.Rows[j1]["RMCOSTVALUE"].ToString();
                                                    FlexProcess[FlexProcess.Rows - 1, 6] = Found1N.Rows[j1]["ProcessCost"].ToString();
                                                    FlexProcess[FlexProcess.Rows - 1, 7] = TotalCost.ToString("F4");
                                                    TotalCostN = TotalCost.ToString("F3");
                                                    if (!String.IsNullOrEmpty(TotalCostN))
                                                    {
                                                        TotalCostND = Convert.ToDouble(TotalCostN);
                                                    }
                                                    else
                                                    {
                                                        TotalCostND = 0;
                                                    }
                                                    Qty = Qty + RmCostD;
                                                    Value = Value + ProcessCostD;
                                                    InvValue = InvValue + InvQtyD;
                                                    TotalC = TotalC + TotalCostND;
                                                }

                                            }

                                        }


                                    }
                           
                                    else
                                    {

                                        if (RMCOST.Rows.Count > 0)
                                        {
                                            var ResultsS = from Row in RMCOST.AsEnumerable()
                                                           where Row.Field<string>("ItemCode") == Found1.Rows[j]["ItemCode"].ToString()
                                                           select Row;
                                            DataTable Found1N = new DataTable();
                                            if (ResultsS.Any())
                                            {
                                                Found1N = ResultsS.CopyToDataTable();
                                            }
                                            if (Found1N.Rows.Count > 0)
                                            {
                                                for (int j1 = 0; j1 < Found1N.Rows.Count; j1++)
                                                {

                                                    RmCost = Found1N.Rows[j1]["RMCOSTVALUE"].ToString();
                                                    ProcessCost = Found1N.Rows[j1]["ProcessCost"].ToString();
                                                    InvQty = Found1.Rows[j]["Closing"].ToString();
                                                    if (!String.IsNullOrEmpty(RmCost))
                                                    {
                                                        RmCostD = Convert.ToDouble(RmCost);
                                                    }
                                                    else
                                                    {
                                                        RmCostD = 0;
                                                    }
                                                    if (!String.IsNullOrEmpty(ProcessCost))
                                                    {
                                                        ProcessCostD = Convert.ToDouble(ProcessCost);
                                                    }
                                                    else
                                                    {
                                                        ProcessCostD = 0;
                                                    }
                                                    if (!String.IsNullOrEmpty(InvQty))
                                                    {
                                                        InvQtyD = Convert.ToDouble(InvQty);
                                                    }
                                                    else
                                                    {
                                                        InvQtyD = 0;
                                                    }
                                                    TotalCost = (RmCostD + ProcessCostD) * InvQtyD;
                                                    FlexProcess[FlexProcess.Rows - 1, 5] = Found1N.Rows[j1]["RMCOSTVALUE"].ToString();
                                                    FlexProcess[FlexProcess.Rows - 1, 6] = Found1N.Rows[j1]["ProcessCost"].ToString();
                                                    FlexProcess[FlexProcess.Rows - 1, 7] = TotalCost.ToString("F3");
                                                    TotalCostN = TotalCost.ToString("F3");
                                                    if (!String.IsNullOrEmpty(TotalCostN))
                                                    {
                                                        TotalCostND = Convert.ToDouble(TotalCostN);
                                                    }
                                                    else
                                                    {
                                                        TotalCostND = 0;
                                                    }
                                                    Qty = Qty + RmCostD;
                                                    Value = Value + ProcessCostD;
                                                    InvValue = InvValue + InvQtyD;
                                                    TotalC = TotalC + TotalCostND;
                                                }
                                            }

                                        }

                                    }
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftBottom);
                                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 4, FlexProcess.Rows - 1, 6, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                   
                                }

                                FlexProcess.AutoSizeCols();
                                FlexProcess.Rows = FlexProcess.Rows + 1;
                                FlexProcess[FlexProcess.Rows - 1, 3] = "TOTAL";
                                FlexProcess[FlexProcess.Rows - 1, 4] = Math.Round(InvValue, 2);
                                FlexProcess[FlexProcess.Rows - 1, 5] = Math.Round(Qty, 2);
                                FlexProcess[FlexProcess.Rows - 1, 6] = Math.Round(Value, 2);
                                FlexProcess[FlexProcess.Rows - 1, 7] = Math.Round(TotalC, 2);

                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 0, FlexProcess.Rows - 1, 3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 7, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignRightBottom);
                                FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexProcess.Rows - 1, 3, FlexProcess.Rows - 1, 7, true);
                            }
                    }
                }
               
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
           
        }

        private void FrmBankStockStatement1_Load(object sender, EventArgs e)
        {
            DateTime now = DateTime.Now;
            DateTime startdate = new DateTime(now.Year, now.Month, 1);
            TxtFrom.Text = startdate.ToString("dd/MM/yyyy");
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockValueRpt");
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

        private void DTP5_ValueChanged_1(object sender, EventArgs e)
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

        private void DTP6_ValueChanged_1(object sender, EventArgs e)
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFrom);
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
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtTo);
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
                MessageBox.Show(ex.Message.ToString());
            }

        }
    }
}
