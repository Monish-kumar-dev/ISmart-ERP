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
    public partial class PopUp : Form
    {
        Form Frm;
        String ScreenName;
        SWOT_MFG.CLSFrm FrmCLS = new SWOT_MFG.CLSFrm();
        public static DataTable MissingItem;
        public static DataTable PurchaseBillItem;
        public static DataTable AttendanceChange;
        public static DataTable OtherReceivable;
        System.Windows.Forms.DataGridView NewGrid;
        String FormName = "";
        DataTable dtvalue = new DataTable();
       
        public PopUp()
        {
            InitializeComponent();
        }

        public void Data(DataTable Dt, Form frm, String ScName, System.Windows.Forms.DataGridView GrdGrn)
        {
            NewGrid = GrdGrn;
            BtnMissingQty.Visible = false;


            if (ScName == "Subcontractor DC")
            {
                BtnRefresh.Visible = false;
                TxtSearch.Visible = false;
                label1.Visible = false;
                LblEmployee.Visible = false;
                TxtEmpcode.Visible = false;
                this.Width = 1000;
                FlxPopup.Width = 990;
                FlxPopup.Height = 700;
                this.Height = 375;
                FlxPopup.AutoSizeCols();
                FormName = "Subcontractor DC";

            }

            if (ScName == "SalesReturn")
            {
                TxtSearch.Visible = false;
                label1.Visible = false;
                BtnRefresh.Visible = false;
                BtnMissingQty.Visible = true;
                LblEmployee.Visible = false;
                TxtEmpcode.Visible = false;
                this.FlxPopup.Styles["Normal"].Border.Style = C1.Win.C1FlexGrid.BorderStyleEnum.Flat;
                FlxPopup.Cols.Count = 8;

                Column checkboxCol = FlxPopup.Cols[7];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 75;
                FlxPopup.Cols[1].Caption = "MainItemCode";
                FlxPopup.Cols[2].Caption = "GridItemCode";
                FlxPopup.Cols[3].Caption = "ItemName";
                FlxPopup.Cols[4].Caption = "ShortageQty";
                FlxPopup.Cols[5].Caption = "Rate";
                FlxPopup.Cols[6].Caption = "Amount";
                FlxPopup.Cols[7].Caption = "Select";
                this.FlxPopup.Cols[1].AllowEditing = false;
                this.FlxPopup.Cols[2].AllowEditing = false;
                this.FlxPopup.Cols[3].AllowEditing = false;
                this.FlxPopup.Cols[4].AllowEditing = false;
                this.FlxPopup.Cols[5].AllowEditing = false;
                this.FlxPopup.Cols[6].AllowEditing = false;
                FlxPopup.Rows.Count = 1;
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    FlxPopup.Rows.Add();
                    FlxPopup[FlxPopup.Rows.Count - 1, 1] = Dt.Rows[i]["MainItemCode"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 2] = Dt.Rows[i]["GridItemCode"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 3] = Dt.Rows[i]["ItemName"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 4] = Dt.Rows[i]["ShortageQty"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 5] = Dt.Rows[i]["Rate"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 6] = Dt.Rows[i]["Amount"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 7] = Dt.Rows[i]["Select"];
                }
                FlxPopup.Subtotal(AggregateEnum.Sum, 0, -1, 4, "Total");
                FlxPopup.Subtotal(AggregateEnum.Sum, 0, -1, 5, "Total");
                FlxPopup.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Total");
            }
            else if (ScName == "AttendanceChange")
            {
                TxtSearch.Visible = false;
                label1.Visible = false;
                BtnRefresh.Visible = false;
                BtnMissingQty.Visible = true;
                LblEmployee.Visible = true;
                TxtEmpcode.Visible = true;
                this.FlxPopup.Styles["Normal"].Border.Style = C1.Win.C1FlexGrid.BorderStyleEnum.Flat;

                FlxPopup.DataSource = Dt;
                FlxPopup.Cols[1].AllowEditing = false;
                FlxPopup.Cols[2].AllowEditing = false;
                FlxPopup.Cols[3].AllowEditing = true;
                Column checkboxCol = FlxPopup.Cols[3];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 75;
                dtvalue = Dt.Copy();
                FormName = "AttendanceChange";
            }
            else if (ScName == "Purchase Bill")
            {
                TxtSearch.Visible = true;
                label1.Visible = true;
                BtnRefresh.Visible = true;
                BtnMissingQty.Visible = true;
                LblEmployee.Visible = false;
                TxtEmpcode.Visible = false;
                this.FlxPopup.Styles["Normal"].Border.Style = C1.Win.C1FlexGrid.BorderStyleEnum.Flat;
                FlxPopup.Cols.Count = 13;

                Column checkboxCol = FlxPopup.Cols[1];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 75;
                FlxPopup.Cols[1].Caption = "Select";
                FlxPopup.Cols[2].Caption = "Grn No";
                FlxPopup.Cols[3].Caption = "Dc/Bill No";
                FlxPopup.Cols[4].Caption = "Dc/Bill Date";
                FlxPopup.Cols[5].Caption = "Material Code";
                FlxPopup.Cols[6].Caption = "Material Name";
                FlxPopup.Cols[7].Caption = "Advised Qty";
                FlxPopup.Cols[8].Caption = "Received Qty";
                FlxPopup.Cols[9].Caption = "UOM";
                FlxPopup.Cols[10].Caption = "Rate";
                FlxPopup.Cols[11].Caption = "PoNo";
                FlxPopup.Cols[12].Visible = false;

                DataTable dt = new DataTable();
                dt.Columns.Add(new DataColumn("Select", typeof(bool)));
                dt.Columns.Add(new DataColumn("Grn No", typeof(string)));
                dt.Columns.Add(new DataColumn("Dc/Bill No", typeof(string)));
                dt.Columns.Add(new DataColumn("Dc/Bill Date", typeof(string)));
                dt.Columns.Add(new DataColumn("Material Code", typeof(string)));
                dt.Columns.Add(new DataColumn("Material Name", typeof(string)));
                dt.Columns.Add(new DataColumn("Advised Qty", typeof(string)));
                dt.Columns.Add(new DataColumn("Received Qty", typeof(string)));
                dt.Columns.Add(new DataColumn("UOM", typeof(string)));
                dt.Columns.Add(new DataColumn("Rate", typeof(string)));
                dt.Columns.Add(new DataColumn("PoNo", typeof(string)));

                this.FlxPopup.Cols[1].AllowEditing = true;
                this.FlxPopup.Cols[2].AllowEditing = false;
                this.FlxPopup.Cols[3].AllowEditing = false;
                this.FlxPopup.Cols[4].AllowEditing = false;
                this.FlxPopup.Cols[5].AllowEditing = false;
                this.FlxPopup.Cols[6].AllowEditing = false;
                this.FlxPopup.Cols[5].AllowEditing = false;
                this.FlxPopup.Cols[7].AllowEditing = false;
                this.FlxPopup.Cols[8].AllowEditing = false;
                this.FlxPopup.Cols[9].AllowEditing = false;
                this.FlxPopup.Cols[10].AllowEditing = false;
                FlxPopup.Rows.Count = 1;
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    FlxPopup.Rows.Add();
                    FlxPopup[FlxPopup.Rows.Count - 1, 1] = Convert.ToInt16(Dt.Rows[i]["Selected"]);
                    FlxPopup[FlxPopup.Rows.Count - 1, 2] = Dt.Rows[i]["GrnNo"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 3] = Dt.Rows[i]["DCNO"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 4] = Dt.Rows[i]["DCDate"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 5] = Dt.Rows[i]["ItemCode"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 6] = Dt.Rows[i]["ItemName"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 7] = Dt.Rows[i]["AdvisedQty"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 8] = Dt.Rows[i]["ReceivedQty"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 9] = Dt.Rows[i]["UOM"].ToString();
                    FlxPopup[FlxPopup.Rows.Count - 1, 10] = Convert.ToDouble(Dt.Rows[i]["Rate"]).ToString("F2");
                    FlxPopup[FlxPopup.Rows.Count - 1, 11] = Dt.Rows[i]["PoNo"];
                    FlxPopup[FlxPopup.Rows.Count - 1, 12] = Dt.Rows[i]["Inspection"];
                    if (Convert.ToInt16(Dt.Rows[i]["Inspection"]) == 1)
                    {
                        FlxPopup.Rows[FlxPopup.Rows.Count - 1].AllowEditing = false;
                        FlxPopup.Rows[FlxPopup.Rows.Count - 1].StyleNew.BackColor = Color.IndianRed;
                    }
                    dt.Rows.Add();
                    dt.Rows[dt.Rows.Count - 1]["Select"] = Convert.ToInt16(Dt.Rows[i]["Selected"]);
                    dt.Rows[dt.Rows.Count - 1]["Grn No"] = Dt.Rows[i]["GrnNo"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["Dc/Bill No"] = Dt.Rows[i]["DCNO"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["Dc/Bill Date"] = Dt.Rows[i]["DCDate"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["Material Code"] = Dt.Rows[i]["ItemCode"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["Material Name"] = Dt.Rows[i]["ItemName"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["Advised Qty"] = Dt.Rows[i]["AdvisedQty"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["Received Qty"] = Dt.Rows[i]["ReceivedQty"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["UOM"] = Dt.Rows[i]["UOM"].ToString();
                    dt.Rows[dt.Rows.Count - 1]["Rate"] = Convert.ToDouble(Dt.Rows[i]["Rate"]).ToString("F2");
                    dt.Rows[dt.Rows.Count - 1]["PoNo"] = Dt.Rows[i]["PoNo"].ToString();
                }
                dtvalue = dt.Copy();
            }



            else
            {
                BtnRefresh.Visible = false;
                TxtSearch.Visible = false;
                label1.Visible = false;
                LblEmployee.Visible = false;
                TxtEmpcode.Visible = false;
                FlxPopup.DataSource = Dt;
                FlxPopup.AllowEditing = false;
            }
            SWOTCommon sw = new SWOTCommon();
            sw.SWRowHeaderNocomp(FlxPopup);
            Frm = frm;
            ScreenName = ScName;
            if (Dt.Columns.Count == 2)
            {
                FlxPopup.Cols[1].Width = 300;
                FlxPopup.Cols[2].Width = 300;
            }
            else
            {
                FlxPopup.AutoSizeCols();
            }
        }

        public void Data1(DataTable Dt, Form frm, String ScName)
        {
            if (ScName == "Other Receivable")
            {
                TxtSearch.Visible = false;
                label1.Visible = false;
                BtnRefresh.Visible = false;
                BtnMissingQty.Visible = true;
                this.FlxPopup.Styles["Normal"].Border.Style = C1.Win.C1FlexGrid.BorderStyleEnum.Flat;
                FlxPopup.Cols.Count = 3;

                Column checkboxCol = FlxPopup.Cols[1];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 75;
                FlxPopup.Cols[1].Caption = "Select";
                FlxPopup.Cols[2].Caption = "Acc Head";
                this.FlxPopup.Cols[1].AllowEditing = true;
                this.FlxPopup.Cols[2].AllowEditing = false;

                FlxPopup.Rows.Count = 1;
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    FlxPopup.Rows.Add();
                    FlxPopup[FlxPopup.Rows.Count - 1, 1] = "";
                    FlxPopup[FlxPopup.Rows.Count - 1, 2] = Dt.Rows[i]["ACCHEAD"].ToString();

                }
                SWOTCommon sw = new SWOTCommon();
                sw.SWRowHeaderNocomp(FlxPopup);
                Frm = frm;
                ScreenName = ScName;
                FlxPopup.AutoSizeCols();
                //if (Dt.Columns.Count == 2)
                //{
                //    FlxPopup.Cols[1].Width = 300;
                //    FlxPopup.Cols[2].Width = 300;
                //}
                //else
                //{
                //    
                //}
            }
        }

        private void FlxPopup_DoubleClick(object sender, EventArgs e)
        {
            if (FlxPopup.RowSel > 0)
            {
                if (ScreenName == "Salesstructrue")
                {
                    FrmCLS.SalesStructuesp = (SWOT_MFG.FrmSalesStructue)Frm;
                    FrmCLS.SalesStructuesp.showGrid(Convert.ToString(FlxPopup[FlxPopup.RowSel, 1]), Convert.ToString(FlxPopup[FlxPopup.RowSel, 2]));               
                    this.Close();
                }
            }
        }

        private void PopUp_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.TaskManagerClosing)
            {
                Environment.Exit(0);
            }
        }

        private void FlxPopup_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Escape)
            {
                this.Close();
            }
        }

        private void FlxPopup_KeyDown(object sender, KeyEventArgs e)
        {
            if (Convert.ToInt32(e.KeyCode) == 13)
            {
                if (FlxPopup.RowSel > 0)
                {
                    if (ScreenName == "Salesstructrue")
                    {
                        FrmCLS.SalesStructuesp = (SWOT_MFG.FrmSalesStructue)Frm;
                        FrmCLS.SalesStructuesp.showGrid(Convert.ToString(FlxPopup[FlxPopup.RowSel, 1]), Convert.ToString(FlxPopup[FlxPopup.RowSel, 2]));
                        this.Close();
                    }
                }
            }
            if (e.KeyCode.Equals(Keys.Escape))
            {
                this.Close();
            }
        }

        private void PopUp_Load(object sender, EventArgs e)
        {
        }

        private void BtnMissingQty_Click(object sender, EventArgs e)
        {
            //MissingItem.Rows.Clear();
            //for (int i = 1; i < FlxPopup.Rows.Count-1; i++)
            //    {
            //        MissingItem.Rows.Add(Convert.ToString(FlxPopup[i, 1]), Convert.ToString(FlxPopup[i, 2]), Convert.ToString(FlxPopup[i, 3]), Convert.ToDouble(FlxPopup[i, 4]), Convert.ToDouble(FlxPopup[i, 5]), Convert.ToDouble(FlxPopup[i, 6]), Convert.ToInt16(FlxPopup[i, 7]));
            //    }
            //this.Close();

            if (ScreenName == "SalesReturn")
            {
                MissingItem.Rows.Clear();
                for (int i = 1; i < FlxPopup.Rows.Count - 1; i++)
                {
                    MissingItem.Rows.Add(Convert.ToString(FlxPopup[i, 1]), Convert.ToString(FlxPopup[i, 2]), Convert.ToString(FlxPopup[i, 3]), Convert.ToDouble(FlxPopup[i, 4]), Convert.ToDouble(FlxPopup[i, 5]), Convert.ToDouble(FlxPopup[i, 6]), Convert.ToInt16(FlxPopup[i, 7]));
                }
            }
            else if (ScreenName == "AttendanceChange")
            {

            }
            else if (ScreenName == "Purchase Bill")
            {
                BtnRefresh_Click(sender, e);
                PurchaseBillItem.Rows.Clear();
                for (int i = 1; i < FlxPopup.Rows.Count; i++)
                {
                    PurchaseBillItem.Rows.Add(
                        "",
                        Convert.ToString(FlxPopup[i, 2]),
                        Convert.ToString(FlxPopup[i, 5]),
                        Convert.ToDouble(FlxPopup[i, 7]),
                        Convert.ToString(FlxPopup[i, 9]),
                        Convert.ToDouble(FlxPopup[i, 10]),
                        Convert.ToString(FlxPopup[i, 11]),
                        "",
                        0,
                        Convert.ToString(FlxPopup[i, 8]),
                        0.00,
                        0,
                        0,
                        Convert.ToInt16(FlxPopup[i, 12]),
                        Convert.ToInt16(FlxPopup[i, 1]),
                        Convert.ToString(FlxPopup[i, 3]),
                        Convert.ToString(FlxPopup[i, 4]),
                        Convert.ToString(FlxPopup[i, 6]));
                }
                SelectGrn();

            }
            else if (ScreenName == "Other Receivable")
            {
                string Acchead = "";
                OtherReceivable.Rows.Clear();
                for (int i = 1; i < FlxPopup.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(FlxPopup[i, 1]) == true)
                    {
                        if ((FlxPopup[i, 2]).ToString().Contains("&"))
                        {
                            Acchead = (FlxPopup[i, 2]).ToString().Replace("&", "&amp;");
                            OtherReceivable.Rows.Add(FlxPopup[i, 2]);
                        }
                        else
                        {
                            Acchead = (FlxPopup[i, 2]).ToString();
                            OtherReceivable.Rows.Add(Acchead);
                        }
                    }
                }
            }
            this.Close();



        }

        public void SelectGrn()
        {
            DataTable Dt = new DataTable();
            if (PopUp.PurchaseBillItem != null)
            {
                if (PopUp.PurchaseBillItem.Rows.Count > 0)
                {
                    for (int i = 0; i < NewGrid.RowCount - 1; i++)
                    {
                        var rows = from row in PopUp.PurchaseBillItem.AsEnumerable()
                                   where (row.Field<string>("GrnNo") == Convert.ToString(NewGrid.Rows[i].Cells[1].Value) && row.Field<string>("ItemCode") == Convert.ToString(NewGrid.Rows[i].Cells[6].Value) && row.Field<string>("PoNo") == Convert.ToString(NewGrid.Rows[i].Cells[14].Value) && row.Field<string>("Selected") == "1")
                                   select row;
                        if (rows.Any())
                        {
                            Dt = rows.CopyToDataTable();
                            if (Dt.Rows.Count > 0)
                            {
                                NewGrid.Rows[i].Cells[0].Value = true;
                            }
                        }
                        else
                        {
                            NewGrid.Rows[i].Cells[0].Value = false;
                        }
                    }
                }
                this.NewGrid.Sort(this.NewGrid.Columns[0], ListSortDirection.Descending);
            }
        }

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            DataTable DS = new DataTable();
            if (dtvalue.Rows.Count > 0)
            {
                string strQuery = "";
                for (int i = 0; i < dtvalue.Columns.Count; i++)
                {
                    if (strQuery != "")
                    {
                        if (i > 0 && (dtvalue.Columns[i].DataType != typeof(int)) && (dtvalue.Columns[i].DataType != typeof(DateTime)) && (dtvalue.Columns[i].DataType != typeof(Decimal)) && (dtvalue.Columns[i].DataType != typeof(Boolean)))
                        {
                            strQuery = strQuery + " OR ";
                        }
                    }
                    if (dtvalue.Columns[i].DataType != typeof(DateTime) && (dtvalue.Columns[i].DataType != typeof(int)) && (dtvalue.Columns[i].DataType != typeof(Decimal)) && (dtvalue.Columns[i].DataType != typeof(Boolean)))
                        strQuery = strQuery + "[" + dtvalue.Columns[i].ColumnName.ToString() + "]" + " LIKE '%" + TxtSearch.Text + "%'";
                }
                DS = dtvalue;
                var filteredTable = DS.Clone();
                var rows = DS.Select(strQuery).ToList();
                rows.ForEach(filteredTable.ImportRow);
                DS = filteredTable;
                if (FormName == "AttendanceChange")
                {
                    FlxPopup.Cols[3].AllowEditing = true;
                    Column checkboxCol = FlxPopup.Cols[3];
                    checkboxCol.DataType = typeof(Boolean);
                    checkboxCol.Width = 75;
                }
                FlxPopup.DataSource = DS;
                if (FormName == "AttendanceChange")
                {
                    FlxPopup.Cols[3].AllowEditing = true;
                    Column checkboxCol = FlxPopup.Cols[3];
                    checkboxCol.DataType = typeof(Boolean);
                    checkboxCol.Width = 75;
                }
            }
        }

        private void FlxPopup_CellChecked(object sender, RowColEventArgs e)
        {
            ////if (ScreenName == "Purchase Bill")
            ////{
            ////    for (int i = 1; i < FlxPopup.Rows.Count; i++)
            ////    {
            ////        for (int j = 0; j < dtvalue.Rows.Count; j++)
            ////        {
            ////            if (Convert.ToString(FlxPopup[i, 1]) == "True")
            ////            {
            ////                if (Convert.ToString(FlxPopup[i, 2]) == Convert.ToString(dtvalue.Rows[j]["Grn No"]))
            ////                {
            ////                    dtvalue.Rows[j]["Select"] = "True";
            ////                }
            ////            }
            ////            else if (Convert.ToString(FlxPopup[i, 1]) == "False")
            ////            {
            ////                if (Convert.ToString(FlxPopup[i, 2]) == Convert.ToString(dtvalue.Rows[j]["Grn No"]))
            ////                {
            ////                    dtvalue.Rows[j]["Select"] = "False";
            ////                }
            ////            }
            ////        }
            ////    }
            ////    TxtSearch.Clear();
            ////}
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            if (ScreenName == "Purchase Bill")
            {
                for (int i = 1; i < FlxPopup.Rows.Count; i++)
                {
                    for (int j = 0; j < dtvalue.Rows.Count; j++)
                    {
                        if (Convert.ToString(FlxPopup[i, 1]) == "True")
                        {
                            if (Convert.ToString(FlxPopup[i, 2]) == Convert.ToString(dtvalue.Rows[j]["Grn No"]) && Convert.ToString(FlxPopup[i, 5]) == Convert.ToString(dtvalue.Rows[j]["Material Code"]))
                            {
                                dtvalue.Rows[j]["Select"] = "True";
                            }
                        }
                        else if (Convert.ToString(FlxPopup[i, 1]) == "False")
                        {
                            if (Convert.ToString(FlxPopup[i, 2]) == Convert.ToString(dtvalue.Rows[j]["Grn No"]) && Convert.ToString(FlxPopup[i, 5]) == Convert.ToString(dtvalue.Rows[j]["Material Code"]))
                            {
                                dtvalue.Rows[j]["Select"] = "False";
                            }
                        }
                    }
                }
                TxtSearch.Clear();
            }
        }

        private void TxtEmpcode_Leave(object sender, EventArgs e)
        {
            try
            {
                String PartNo,  OrderNo;
                int count = 0;
                for (int i = 0; i < FlxPopup.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(FlxPopup[i + 1, 1]);

                    OrderNo = Convert.ToString(FlxPopup[i + 1, 2]);
                    if ((PartNo).ToUpper() == (TxtEmpcode.Text).ToUpper())
                    {
                        FlxPopup.Select(i + 1, 1);
                        count = count + 1;
                        return;
                    }
                    else if ((((OrderNo).Trim()).Replace(" ","")).ToUpper() == (((TxtEmpcode.Text).Trim()).Replace(" ","").ToUpper()))
                    {
                        FlxPopup.Select(i + 1, 2);
                        count = count + 1;
                        return;
                    }

                }
                if (count == 0)
                {
                    MessageBox.Show("Enter Text not in Despatch Plan");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
