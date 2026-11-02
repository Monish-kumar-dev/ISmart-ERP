using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

using System.Globalization;


namespace SWOT_MFG
{
    public partial class FoodDeductionRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
      //  DataTable dt = new DataTable();
        DataTable SelectData = new DataTable();
        string CurrentData = "";
        String EmployeeCode = "";
        public FoodDeductionRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

        }

        private void FoodDeductionRpt_Load(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FoodDeductionRpt");
            FrmV.ShowDialog(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FoodDeductionRpt");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }


       

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FoodDeductionRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }


        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select Distinct a.WorkingLocation,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where b.LocationCode=a.WorkingLocation", "Location", "a.WorkingLocation", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            Cursor = Cursors.WaitCursor;
            CurrentData = "First";
            LoadRpt1(CurrentData);
            Cursor = Cursors.No;

        }


  

     /* private void LoadRpt1(string CurrentData)
        {
            if (CurrentData != "First")
                return;

            // ======== Initialize grid ========
            GrdInv.Rows = 4;
            GrdInv.Cols = 2;
            GrdInv.FixedRows = 4;
            GrdInv.FixedCols = 0;
            GrdInv.AllowMerging = AllowMergingEnum.FixedOnly;

            int monthDays = DateTime.DaysInMonth(
                Convert.ToInt32(TxtYear.Text),
                CmbMonth.SelectedIndex + 1);

            GrdInv.Cols += monthDays; // day columns
            GrdInv.Cols += 1;         // TOTAL column

            // ======== Set header values ========
            GrdInv[0, 0] = SW.strCompanyName;
            GrdInv[1, 0] = "Food Deduction Summary  " +
                           CmbMonth.Text + "-" +
                           SW.SWDateNow().ToString("yy");

            for (int r = 0; r <= 2; r++)
            {
                GrdInv.set_MergeRow(r, true);
            }

            // ======== Column headers ========
            GrdInv[3, 0] = "Employee Code";
            GrdInv[3, 1] = "Employee Name";

            for (int i = 1; i <= monthDays; i++)
            {
                GrdInv[2, i + 1] = "Dates";
                GrdInv[3, i + 1] = i.ToString();
            }

            GrdInv[3, GrdInv.Cols - 1] = "TOTAL";

            // ======== Header alignment ========
            GrdInv.set_Cell(
                C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment,
                0, 0,
                3, GrdInv.Cols - 1,
                C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter
            );

            GrdInv.AutoSizeCols();

            // ======== Fetch data ========
            DataTable DtDataAcc = new DataTable();
            DtDataAcc.Columns.Add("Operation", typeof(string));

            DataTable dt4 = BL.SelectFoodDeductionRpt(
                CmbMonth.Text, TxtYear.Text, "Monthwise",
                DtDataAcc, TxtLocationCode.Text);

            DataTable dt5 = BL.SelectFoodDeductionRpt(
                CmbMonth.Text, TxtYear.Text, "MonthwiseDetailed",
                DtDataAcc, TxtLocationCode.Text);

            // ======== Fill employee rows ========
            if (dt4.Rows.Count > 0)
            {
                for (int l = 0; l < dt4.Rows.Count; l++)
                {
                    GrdInv.Rows += 1;
                    int rowIndex = GrdInv.Rows - 1;

                    string empCode = dt4.Rows[l]["EmployeeCode"].ToString();

                    GrdInv[rowIndex, 0] = empCode;
                    GrdInv[rowIndex, 1] = dt4.Rows[l]["EmployeeName"].ToString();

                    // Day-wise values
                    for (int k = 2; k < GrdInv.Cols - 1; k++)
                    {
                        object headerVal = GrdInv[3, k];
                        int dayNo;

                        if (headerVal == null ||
                            !int.TryParse(headerVal.ToString(), out dayNo))
                            continue;

                        DataRow foundRow =
                            (from r in dt5.AsEnumerable()
                             where r.Field<string>("EmployeeCode") == empCode
                                && r.Field<int>("DayNo") == dayNo
                             select r).FirstOrDefault();

                        GrdInv[rowIndex, k] =
                            (foundRow != null && foundRow["Qty"] != DBNull.Value)
                            ? Math.Round(Convert.ToDouble(foundRow["Qty"]))
                            : 0;
                    }

                    // Row TOTAL
                    double rowTotal = 0;
                    for (int c = 2; c < GrdInv.Cols - 1; c++)
                    {
                        double val;
                        if (double.TryParse(Convert.ToString(GrdInv[rowIndex, c]), out val))
                            rowTotal += val;
                    }

                    GrdInv[rowIndex, GrdInv.Cols - 1] = rowTotal;
                }
            }

            // ======== Remove existing TOTAL row (if any) ========
            for (int r = GrdInv.Rows - 1; r >= 4; r--)
            {
                if (Convert.ToString(GrdInv[r, 0]) == "TOTAL")
                {
                    GrdInv.Rows -= 1;
                }
            }

            // ======== Add new TOTAL row ========
            GrdInv.Rows += 1;
            int totalRowIndex = GrdInv.Rows - 1;

            GrdInv[totalRowIndex, 0] = "TOTAL";
            GrdInv[totalRowIndex, 1] = ""; // no name

            // ======== Column totals ========
            for (int c = 2; c < GrdInv.Cols - 1; c++)
            {
                double colTotal = 0;

                for (int r = 4; r < totalRowIndex; r++)
                {
                    double val;
                    if (double.TryParse(Convert.ToString(GrdInv[r, c]), out val))
                        colTotal += val;
                }

                GrdInv[totalRowIndex, c] = colTotal;
            }

            // ======== Grand total ========
            double grandTotal = 0;
            for (int c = 2; c < GrdInv.Cols - 1; c++)
            {
                double val;
                if (double.TryParse(Convert.ToString(GrdInv[totalRowIndex, c]), out val))
                    grandTotal += val;
            }

            GrdInv[totalRowIndex, GrdInv.Cols - 1] = grandTotal;

            // ======== Highlight TOTAL row ========
            GrdInv.set_Cell(
                C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor,
                totalRowIndex, 0,
                totalRowIndex, GrdInv.Cols - 1,
                Color.PapayaWhip);

            GrdInv.AutoSizeCols();
        }

      private void button3_Click(object sender, EventArgs e)
      {
          SaveFileDialog sfd = new SaveFileDialog();
          sfd.Filter = "Excel (*.xls)|*.xls";
          if (sfd.ShowDialog() == DialogResult.OK)
          {
              GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
              System.Diagnostics.Process.Start(sfd.FileName);
          }
      }

      private void BtnRef_Click(object sender, EventArgs e)
      {
          GrdInv.Rows = 1;
          string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
          TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
          CmbMonth.SelectedIndex = Convert.ToInt16(S) - 1;
          SW.SWFormColor(this);
          
      }*/

        private void LoadRpt1(string CurrentData)
        {
            if (CurrentData != "First")
                return;

            // ================= GRID INITIALIZATION =================
            GrdInv.Rows = 4;
            GrdInv.Cols = 2;
            GrdInv.FixedRows = 4;
            GrdInv.FixedCols = 0;
            GrdInv.AllowMerging = AllowMergingEnum.FixedOnly;

            int monthDays = DateTime.DaysInMonth(
                Convert.ToInt32(TxtYear.Text),
                CmbMonth.SelectedIndex + 1);

            GrdInv.Cols += monthDays; // day columns
            GrdInv.Cols += 1;         // TOTAL column

            // ================= HEADER SETUP =================
            for (int i = 0; i < GrdInv.Cols; i++)
            {
                GrdInv[0, i] = SW.strCompanyName;
                GrdInv[1, i] = "Food Deduction Summary   " +
                               CmbMonth.Text + "-" +
                               SW.SWDateNow().ToString("yy");
            }

            GrdInv[2, 0] = "Employee Code";
            GrdInv[3, 0] = "Employee Code";

            GrdInv[2, 1] = "Employee Name";
            GrdInv[3, 1] = "Employee Name";

            for (int d = 1; d <= monthDays; d++)
            {
                GrdInv[2, d + 1] = "Dates";
                GrdInv[3, d + 1] = d;
            }

            GrdInv[2, GrdInv.Cols - 1] = "TOTAL";
            GrdInv[3, GrdInv.Cols - 1] = "TOTAL";

            GrdInv.AutoSizeCols();

            // ================= GET DATA =================
            DataTable DtDataAcc = new DataTable();
            DtDataAcc.Columns.Add("Operation", typeof(string));

            DataTable dt4 = BL.SelectFoodDeductionRpt(
                CmbMonth.Text, TxtYear.Text, "Monthwise",
                DtDataAcc, TxtLocationCode.Text);

            DataTable dt5 = BL.SelectFoodDeductionRpt(
                CmbMonth.Text, TxtYear.Text, "MonthwiseDetailed",
                DtDataAcc, TxtLocationCode.Text);

            // ================= FILL GRID =================
            if (dt4.Rows.Count > 0)
            {
                for (int l = 0; l < dt4.Rows.Count; l++)
                {
                    GrdInv.Rows += 1;
                    int rowIndex = GrdInv.Rows - 1;

                    string empCode = dt4.Rows[l]["EmployeeCode"].ToString();

                    GrdInv[rowIndex, 0] = empCode;
                    GrdInv[rowIndex, 1] = dt4.Rows[l]["EmployeeName"].ToString();

                    // -------- Day wise values --------
                    for (int k = 2; k < GrdInv.Cols - 1; k++)
                    {
                        object headerVal = GrdInv[3, k];
                        int dayNo;

                        if (headerVal == null || !int.TryParse(headerVal.ToString(), out dayNo))
                            continue;

                        DataRow foundRow =
                            (from r in dt5.AsEnumerable()
                             where r.Field<string>("EmployeeCode") == empCode
                                && r.Field<int>("DayNo") == dayNo
                             select r).FirstOrDefault();

                        if (foundRow != null && foundRow["Qty"] != DBNull.Value)
                            GrdInv[rowIndex, k] = Math.Round(Convert.ToDouble(foundRow["Qty"]));
                        else
                            GrdInv[rowIndex, k] = 0;
                    }

                    // -------- ROW TOTAL calculation --------
                    double rowTotal = 0;
                    for (int c = 2; c < GrdInv.Cols - 1; c++)
                    {
                        double val;
                        if (double.TryParse(Convert.ToString(GrdInv[rowIndex, c]), out val))
                            rowTotal += val;
                    }
                    GrdInv[rowIndex, GrdInv.Cols - 1] = rowTotal;
                }
            }

            // ======== REMOVE EXISTING TOTAL ROW IF ANY ========
            for (int r = GrdInv.Rows - 1; r >= 4; r--)
            {
                if (Convert.ToString(GrdInv[r, 0]) == "TOTAL")
                {
                    GrdInv.Rows -= 1; // remove old total
                }
            }

            // ================= ADD NEW TOTAL ROW =================
            GrdInv.Rows += 1;
            int totalRowIndex = GrdInv.Rows - 1;

            GrdInv[totalRowIndex, 0] = "TOTAL";
            GrdInv[totalRowIndex, 1] = ""; // only one total label

            // -------- COLUMN TOTALS --------
            for (int c = 2; c < GrdInv.Cols - 1; c++)
            {
                double colTotal = 0;

                for (int r = 4; r < totalRowIndex; r++)
                {
                    double val;
                    if (double.TryParse(Convert.ToString(GrdInv[r, c]), out val))
                        colTotal += val;
                }

                GrdInv[totalRowIndex, c] = colTotal;
            }

            // -------- GRAND TOTAL --------
            double grandTotal = 0;
            for (int c = 2; c < GrdInv.Cols - 1; c++)
            {
                double val;
                if (double.TryParse(Convert.ToString(GrdInv[totalRowIndex, c]), out val))
                    grandTotal += val;
            }
            GrdInv[totalRowIndex, GrdInv.Cols - 1] = grandTotal;

            // ================= MERGE & STYLE =================
            GrdInv.set_MergeRow(0, true);
            GrdInv.set_MergeRow(1, true);
            GrdInv.set_MergeRow(2, true);

            GrdInv.set_MergeCol(0, true);
            GrdInv.set_MergeCol(1, true);
            GrdInv.set_MergeCol(GrdInv.Cols - 1, true);

            GrdInv.set_Cell(
                C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold,
                totalRowIndex, 0,
                totalRowIndex, GrdInv.Cols - 1,
                true);

            GrdInv.set_Cell(
                C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor,
                totalRowIndex, 0,
                totalRowIndex, GrdInv.Cols - 1,
                Color.PapayaWhip);

            GrdInv.set_Cell(
                C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor,
                totalRowIndex, 0,
                totalRowIndex, GrdInv.Cols - 1,
                Color.Black);

            GrdInv.AutoSizeCols();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRef_Click(object sender, EventArgs e)
        {
            GrdInv.Rows = 1;
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            CmbMonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);
         
        }

      
     
    }
}
