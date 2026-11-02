using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Windows.Forms.DataVisualization.Charting;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop;
using Microsoft.Office.Interop.Excel;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmStockValuation: Form
    {
        string[] List = new string[6];
        string CurrentData = "Category";
        String ReportType = "";
        string ItemCategory = "";
        string ItemCode = "";
        int Count = 0;
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmStockValuation()
        {
            InitializeComponent();
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

              
                     
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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

            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "" && TxtFrom.Text!="" & TxtTo.Text !="" )
            {
                Count = 0;
                ItemCategory = "";
                ItemCode = "";
                CurrentData = "Summary";
                Process1(CurrentData,"");
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }
        private void ProcessRpt(string Level, string ItemCode)
        {

            System.Data.DataTable DtData = new System.Data.DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MainGroup", typeof(string)));

            foreach (var item in listBox1.CheckedItems)
            {
                var row = (item as DataRowView).Row;
                DRow = DtData.NewRow();
                DRow["MainGroup"] = row["MainGroup"];
                DtData.Rows.Add(DRow);
            }

            System.Data.DataTable DtData1 = new System.Data.DataTable();
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("MainGroup", typeof(string)));

            foreach (var item in listBox2.CheckedItems)
            {
                var row = (item as DataRowView).Row;
                DRow1 = DtData1.NewRow();
                DRow1["MainGroup"] = row["SubGroup"];
                DtData1.Rows.Add(DRow1);
            }

            DataSet DS = new DataSet();
            DS.Tables.Add(DtData);
            DS.Tables.Add(DtData1);
            string XML = DS.GetXml();

            System.Data.DataTable Data = new System.Data.DataTable();
            Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", ItemCode, Level, "Stock Summary", XML, MdlAuto.StrAccYearNew);
            
        }

        private void Process1(string Level,string ItemCode)
        {

            System.Data.DataTable DtData = new System.Data.DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MainGroup", typeof(string)));

            foreach (var item in listBox1.CheckedItems)
            {
                var row = (item as DataRowView).Row;
                DRow = DtData.NewRow();
                DRow["MainGroup"] = row["MainGroup"];
                DtData.Rows.Add(DRow);
            }

            System.Data.DataTable DtData1 = new System.Data.DataTable();
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("MainGroup", typeof(string)));

            foreach (var item in listBox2.CheckedItems)
            {
                var row = (item as DataRowView).Row;
                DRow1 = DtData1.NewRow();
                DRow1["MainGroup"] = row["SubGroup"];
                DtData1.Rows.Add(DRow1);
            }

            DataSet DS = new DataSet();
            DS.Tables.Add(DtData);
            DS.Tables.Add(DtData1);
            string XML = DS.GetXml();
            ReportType = SW.SWGet_Name("Type", "Tbl_StkValuationSettingScreen", "Flag", "Stock valuation");
            System.Data.DataTable Data = new System.Data.DataTable();
            if (ReportType == "Actual")
            {

                Data = BL.StockValueSummaryActual(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", ItemCode, Level, "Stock Summary", XML, MdlAuto.StrAccYearNew);
            }
            else
            {
                Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", ItemCode, Level, "Stock Summary", XML, MdlAuto.StrAccYearNew);
            }
            if (Data.Rows.Count > 0)
            {
                GrdSummary.Rows.Fixed = 1;
                GrdSummary.DataSource = Data;
                SW.SWRowHeaderNoComp(GrdSummary);
                GrdSummary.AutoSizeCols();
                C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                cc1.BackColor = Color.Tomato;
                this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];

            }
            else
            {
                GrdSummary.DataSource = null;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
              GrdSummary.DataSource = null;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            System.Data.DataTable Data = new System.Data.DataTable();
            Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "MainGroup", "", MdlAuto.StrAccYearNew);
            listBox1.DataSource = Data;
            listBox1.DisplayMember = "MainGroupName";
            listBox1.ValueMember = "MainGroup";

            Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "subGroup", "", MdlAuto.StrAccYearNew);
            listBox2.DataSource = Data;
            listBox2.DisplayMember = "SubGroupName";
            listBox2.ValueMember = "SubGroup";
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (GrdSummary.Rows.Count > 0 && CurrentData == "Summary")
            {
                try
                {
                    Microsoft.Office.Interop.Excel.Application ExcelApp = new Microsoft.Office.Interop.Excel.Application();
                    Workbook ExcelWorkBook = null;
                    Worksheet ExcelWorkSheet = null;
                    ExcelWorkBook = ExcelApp.Workbooks.Add();

                    for (int i = 1; i < GrdSummary.Rows.Count - 1; i++)
                    {
                        ExcelWorkBook.Worksheets.Add();
                        ExcelWorkSheet = (Microsoft.Office.Interop.Excel.Worksheet)ExcelWorkBook.ActiveSheet;
                        ExcelWorkSheet.Name = Convert.ToString(GrdSummary[i, 1]);

                        System.Data.DataTable DtData = new System.Data.DataTable();
                        DataRow DRow = null;
                        DtData.Columns.Add(new DataColumn("MainGroup", typeof(string)));

                        foreach (var item in listBox1.CheckedItems)
                        {
                            var row = (item as DataRowView).Row;
                            DRow = DtData.NewRow();
                            DRow["MainGroup"] = row["MainGroup"];
                            DtData.Rows.Add(DRow);
                        }

                        System.Data.DataTable DtData1 = new System.Data.DataTable();
                        DataRow DRow1 = null;
                        DtData1.Columns.Add(new DataColumn("MainGroup", typeof(string)));

                        foreach (var item in listBox2.CheckedItems)
                        {
                            var row = (item as DataRowView).Row;
                            DRow1 = DtData1.NewRow();
                            DRow1["MainGroup"] = row["SubGroup"];
                            DtData1.Rows.Add(DRow1);
                        }

                        DataSet DS = new DataSet();
                        DS.Tables.Add(DtData);
                        DS.Tables.Add(DtData1);
                        string XML = DS.GetXml();


                        System.Data.DataTable Data = new System.Data.DataTable();
                        Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", Convert.ToString(GrdSummary[i, 1]), "Stock Summary",XML, MdlAuto.StrAccYearNew);
                        if (Data.Rows.Count > 0)
                        {

                            for (int col = 1; col <= Data.Columns.Count; col++)
                                ExcelWorkSheet.Cells[1, col] = Data.Columns[col - 1].ColumnName;

                            for (int j = 0; j < Data.Rows.Count; j++)
                            {
                                for (int k = 0; k < Data.Columns.Count; k++)
                                {
                                    ExcelWorkSheet.Cells[j + 2, k + 1] = Data.Rows[j][k];
                                }
                            }
                        }
                    }

                    ExcelWorkBook.Worksheets.Add();
                    ExcelWorkSheet = (Microsoft.Office.Interop.Excel.Worksheet)ExcelWorkBook.ActiveSheet;
                    ExcelWorkSheet.Name = "Over All";
                    for (int i = 0; i < GrdSummary.Rows.Count; i++)
                    {
                        ExcelWorkSheet.Cells[i +1, 1] = GrdSummary[i, 1];
                        ExcelWorkSheet.Cells[i+1, 2] = GrdSummary[i, 2];
                    }


                    SaveFileDialog sfd = new SaveFileDialog();
                    sfd.Filter = "Excel (*.xls)|*.xls";
                    if (sfd.ShowDialog() == DialogResult.OK)
                    {
                        ExcelWorkBook.SaveAs(sfd.FileName);
                        ExcelWorkBook.Close();
                        ExcelApp.Quit();
                        Marshal.ReleaseComObject(ExcelWorkSheet);
                        Marshal.ReleaseComObject(ExcelWorkBook);
                        Marshal.ReleaseComObject(ExcelApp);
                        System.Diagnostics.Process.Start(sfd.FileName);
                    }
                    else
                    {
                        ExcelWorkBook.Close();
                        ExcelApp.Quit();

                        Marshal.ReleaseComObject(ExcelWorkSheet);
                        Marshal.ReleaseComObject(ExcelWorkBook);
                        Marshal.ReleaseComObject(ExcelApp);
                    }
                
                }
                catch (Exception exHandle)
                {
                 
                }
                finally
                {
                    foreach (Process process in Process.GetProcessesByName("Excel"))
                    process.Kill();
                }
            }
            else
            {
                SaveFileDialog sfd = new SaveFileDialog();

                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }



        private void FrmScheduleSummary_Load(object sender, EventArgs e)
        {

        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Stock value Summary");
            FrmV.Show(this);
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Stock value Summary");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Stock value Summary");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        
         
 
        private void GrdSummary_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdSummary.RowSel > 0)
            {
                int selectedRow = GrdSummary.Row;
                int LastRow = GrdSummary.Rows.Count - 1;
                if (e.KeyCode == Keys.Enter)
                {
                    if (Count == 0 || Count == 1)
                    {
                        Count++;
                        if (Count == 1)
                        {
                            if (LastRow != selectedRow)
                            {
                                ItemCategory = Convert.ToString(GrdSummary[selectedRow, 1]);
                            }
                            else
                            {
                                Count--;
                            }
                        }

                        if (Count == 1)
                        {
                            Process1(ItemCategory, "");
                            CurrentData = "Category";

                        }
                        else if (Count == 2 && ItemCategory == "SF")
                        {
                            ItemCode = Convert.ToString(GrdSummary[selectedRow, 2]);
                            Process1("PartStock", ItemCode);
                        }
                        else if (Count == 2 && ItemCategory == "WIP")
                        {
                            ItemCode = Convert.ToString(GrdSummary[selectedRow, 2]);
                            Process1("IssueStock", ItemCode);
                        }

                    }
                }

                else if (e.KeyCode == Keys.Back)
                {
                    if (Count == 1)
                    {
                        CurrentData = "Summary";
                        Process1("Summary", "");
                        Count--;
                        ItemCategory = "";
                    }

                    if ((Count > 0 && Count < 3))
                    {
                        Process1(ItemCategory, "");
                        CurrentData = "Summary";
                        Count--;

                    }

                }
               // else if (e.KeyCode == Keys.P)
                else if (e.Control && e.KeyCode == Keys.P)
                {
                    
                        if (Count == 0 || Count == 1)
                        {
                            Count++;
                            if (Count == 1)
                            {
                                if (LastRow != selectedRow)
                                {
                                    ItemCategory = Convert.ToString(GrdSummary[selectedRow, 1]);
                                }
                                else
                                {
                                    Count--;
                                }
                            }
                        }
                        if (Count == 1)
                        {
                            if (ItemCategory == "RM")
                            {
                                ProcessRpt(ItemCategory, "");
                                CurrentData = "Category";

                                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    FrmRptView frmrep = new FrmRptView("Reports\\RMValueSummaryReport.rpt", "", "Bt", "", "", 0, "");
                                    frmrep.Show();
                                    frmrep.BringToFront();
                                }
                            }
                            Count--;


                        }
                    }

                }
            
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmStockSummary_Load(object sender, EventArgs e)
        {
            DateTime a;
            DTP5.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            a = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            //  DTP3.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            DTP6.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            System.Data.DataTable Data = new System.Data.DataTable();
            Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "MainGroup", "", MdlAuto.StrAccYearNew);
            listBox1.DataSource = Data;
            listBox1.DisplayMember = "MainGroupName";
            listBox1.ValueMember = "MainGroup";

            Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "subGroup", "", MdlAuto.StrAccYearNew);
            listBox2.DataSource = Data;
            listBox2.DisplayMember = "SubGroupName";
            listBox2.ValueMember = "SubGroup";
            // BL.StockSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "","", "ItemValue");
            List[0] = "FG";
            List[1] = "Main Store";
            List[2] = "RM";
            List[3] = "SC";
            List[4] = "SF";
            List[5] = "WIP";
        }

        private void listBox1_Validated(object sender, EventArgs e)
        {
            System.Data.DataTable DtData = new System.Data.DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MainGroup", typeof(string)));

            foreach (var item in listBox1.CheckedItems)
            {
                var row = (item as DataRowView).Row;
                DRow = DtData.NewRow();
                DRow["MainGroup"] = row["MainGroup"];
                DtData.Rows.Add(DRow);
            }

            DataSet DS = new DataSet();
            DS.Tables.Add(DtData);
            string XML = DS.GetXml();

            System.Data.DataTable Data = new System.Data.DataTable();
            Data = BL.StockValueSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "subGroup", XML, MdlAuto.StrAccYearNew);
            listBox2.DataSource = Data;
            listBox2.DisplayMember = "SubGroupName";
            listBox2.ValueMember = "SubGroup";


            for (int i = 0; i < listBox2.Items.Count; i++)
            {
                listBox2.SetItemChecked(i, true);
            }

        }

        private void listBox2_Validated(object sender, EventArgs e)
        {
            //System.Data.DataTable DtData = new System.Data.DataTable();
            //DataRow DRow = null;
            //DtData.Columns.Add(new DataColumn("MainGroup", typeof(string)));

            //foreach (var item in listBox2.CheckedItems)
            //{
            //    var row = (item as DataRowView).Row;
            //    DRow = DtData.NewRow();
            //    DRow["MainGroup"] = row["SubGroup"];
            //    DtData.Rows.Add(DRow);
            //}

            //DataSet DS = new DataSet();
            //DS.Tables.Add(DtData);
            //string XML = DS.GetXml();

            //System.Data.DataTable Data = new System.Data.DataTable();
            //Data = BL.StockSummary(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "MainGroup", XML);
            //listBox1.DataSource = Data;
            //listBox1.DisplayMember = "MainGroupName";
            //listBox1.ValueMember = "MainGroup";

            //for (int i = 0; i < listBox1.Items.Count; i++)
            //{
            //    listBox1.SetItemChecked(i, true);
            //}
        }

        private void ChkStateAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkStateAll.Checked == true)
            {
                for (int i = 0; i < listBox1.Items.Count; i++)
                {
                    listBox1.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < listBox1.Items.Count; i++)
                {
                    listBox1.SetItemChecked(i, false);
                }
            }
        }

        private void ChkCatAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCatAll.Checked == true)
            {
                for (int i = 0; i < listBox2.Items.Count; i++)
                {
                    listBox2.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < listBox2.Items.Count; i++)
                {
                    listBox2.SetItemChecked(i, false);
                }
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtFrom.Focus();
                    }

                    if (SW.SWValidateDateNew(TxtFrom.Text) == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    }
                }
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtTo.Focus();
                    }

                    if (SW.SWValidateDateNew(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {

            if (TxtLocationCode.Text != "" && TxtFrom.Text != "" & TxtTo.Text != "")
            {
                string Str = SW.SWGet_NameThree("PType", "Tbl_StockValue", "LocationCode", TxtLocationCode.Text, "MonthNo", Convert.ToDateTime(TxtTo.Text).AddMonths(1).Month.ToString(), "PYear", Convert.ToDateTime(TxtTo.Text).AddMonths(1).Year.ToString());
                if (Convert.ToString(Str) == "")
                {
                    System.Data.DataTable Data = BL.StockValueSummarySave(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "Stock Summary", "", MdlAuto.StrAccYearNew);
                    string ErrorResult = BL.checkErrorinDatatable(Data);
                    if (ErrorResult == "No Error" || ErrorResult == "No Records")
                    {
                        MessageBox.Show(Data.Rows[0][0].ToString(), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else
                {
                    MessageBox.Show("Save not allowed");
                }
            }
            else
            {
                MessageBox.Show("Plesae fill Mandatory Fields");
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "" && TxtFrom.Text != "" & TxtTo.Text != "")
            {
                DbLayer dblay = new DbLayer();
                SqlParameter[] sqlparams = new SqlParameter[3];
                sqlparams[0] = new SqlParameter("@LocationCode", TxtLocationCode.Text);
                sqlparams[1] = new SqlParameter("@FromDate", TxtFrom.Text);
                sqlparams[2] = new SqlParameter("@ToDate", TxtTo.Text);
                dblay.SWExecuteNonQuery("USPS_BOMCOSTExampleFinalValue", sqlparams);
            }
        }

        private void label4_Click(object sender, EventArgs e)
        {

        }
    }
}
