using System;
using System.IO;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;           // EXCEL APPLICATION.
using ExcelAutoFormat = Microsoft.Office.Interop.Excel.XlRangeAutoFormat;       // TO AUTOFORMAT THE SHEET.
using System.Web.Script.Serialization;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmGSTRRpt : Form
    {
        Blayer BL = new Blayer();
        int iRowCnt = 5;

        public FrmGSTRRpt()
        {
            InitializeComponent();
        }

        
        private void BtnShow_Click(object sender, EventArgs e)
        {
            if (ChkGSTR.Checked == true)
            {
                if (CmbRptType.Text == "B2B")
                {
                    DataTable Dt = BL.GSTR(CmbRptType.Text, DtpFromDt.Text, DtpToDt.Text);
                    if (Dt.Rows.Count > 0)
                    {
                        GrdGST.DataSource = Dt;
                        GenerateJsonFile(Dt, CmbRptType.Text);
                    }
                }
                else if (CmbRptType.Text == "exp")
                {

                   DataTable Dt = BL.GSTR(CmbRptType.Text, DtpFromDt.Text, DtpToDt.Text);
                    if (Dt.Rows.Count > 0)
                    {
                        GrdGST.DataSource = Dt;
                        GenerateJsonFile(Dt, CmbRptType.Text);
                    }
                }
                else if(CmbRptType.Text == "hsn")
                {
                    DataTable Dt = BL.GSTR(CmbRptType.Text, DtpFromDt.Text, DtpToDt.Text);
                    if (Dt.Rows.Count > 0)
                    {
                        GrdGST.DataSource = Dt;
                        GenerateJsonFile(Dt, CmbRptType.Text);
                    }
                }
                else if (CmbRptType.Text == "docs")
                {
                    DataTable Dt = BL.GSTR(CmbRptType.Text, DtpFromDt.Text, DtpToDt.Text);
                    if (Dt.Rows.Count > 0)
                    {
                        GrdGST.DataSource = Dt;
                        GenerateJsonFile(Dt, CmbRptType.Text);
                    }
                }

            }
            else
            {
                DataTable Dt = BL.GSTR(CmbRptType.Text, DtpFromDt.Text, DtpToDt.Text);
                if (Dt.Rows.Count > 0)
                {
                    GrdGST.DataSource = Dt;
                    GenerateJsonFile(Dt, CmbRptType.Text);
                }
            }

        }

        private void FrmGSTRRpt_Load(object sender, EventArgs e)
        {
            RadDate.Checked = true;

        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            if (ChkGSTR.Checked == true)
            {
                Cursor.Current = Cursors.WaitCursor;
                string path = Application.StartupPath.Replace(@"\Debug", "") + @"\GST\GSTR-1_33AAAFC0418N1ZS (2).xls";
                try
                {
                    #region Test Code

                    /*  Microsoft.Office.Interop.Excel.Application oXL = null;
                Microsoft.Office.Interop.Excel._Workbook oWB = null;
                Microsoft.Office.Interop.Excel._Worksheet oSheet = null;

                //Excel.Application xlAppToUpload = new Excel.Application();

                //Excel.Worksheet xlWorkSheetToUpload = default(Excel.Worksheet);
                //xlWorkSheetToUpload = xlAppToUpload.Sheets["b2b"];

                // SHOW THE EXCEL SHEET. 
                // SETTING IT VISIBLE WILL ALLOW YOU TO SEE HOW IT WRITES DATA TO EACH CELL.
                //xlAppToUpload.Visible = true;

                if (GrdGST.Rows > 0)
                {
                    iRowCnt = 4;                      // ROW AT WHICH PRINT WILL START.

                    oXL = new Microsoft.Office.Interop.Excel.Application();
                    //oWB = oXL.Workbooks.Open("D:\\Harish-Sandbox\\Projects\\Enterprise_V4\\SourceCode\\Enterprise\\ISmart\\bin\\GST\\GSTR-1_33AAAFC0418N1ZS.xls");
                    oWB = oXL.Workbooks.Open(path);
                    oSheet = String.IsNullOrEmpty("b2b") ? (Microsoft.Office.Interop.Excel._Worksheet)oWB.ActiveSheet : (Microsoft.Office.Interop.Excel._Worksheet)oWB.Worksheets["b2b"];


                    // SHOW THE HEADER BOLD AND SET FONT AND SIZE.
                    xlWorkSheetToUpload.Cells[1, 1].value = "Employee Details";
                    xlWorkSheetToUpload.Cells[1, 1].FONT.NAME = "Calibri";
                    xlWorkSheetToUpload.Cells[1, 1].Font.Bold = true;
                    xlWorkSheetToUpload.Cells[1, 1].Font.Size = 20;

                    // MERGE CELLS OF THE HEADER.
                    xlWorkSheetToUpload.Range["A1:E1"].MergeCells = true;
                    
                    // SHOW COLUMNS ON THE TOP.
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 1].value = "GSTIN/UIN of Recipient";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 2].value = "Invoice Number";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 3].value = "Invoice date";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 4].value = "Invoice Value";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 5].value = "Place Of Supply";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 6].value = "Reverse Charge";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 7].value = "Place Of Supply";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 8].value = "Place Of Supply";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 9].value = "Place Of Supply";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 10].value = "Place Of Supply";
                    xlWorkSheetToUpload.Cells[iRowCnt - 1, 11].value = "Place Of Supply";

                    // NOW WRITE DATA TO EACH CELL.
                    // SHOW THE HEADER BOLD AND SET FONT AND SIZE.

                    oSheet.Rows.Clear();

                    oSheet.Cells[1, 1].value = "Summary For B2B(4)";
                    oSheet.Cells[1, 1].Font.color = Color.White;
                    oSheet.Cells[1, 1].FONT.NAME = "Times New Roman";
                    oSheet.Cells[1, 1].Font.Bold = true;
                    oSheet.Cells[1, 1].Font.Size = 11;
                    
                    oSheet.Cells[1, 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                    for (int l = 1; l < 13; l++)
                    {
                        oSheet.Cells[2, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                    }

                    for (var i = 0; i < GrdGST.Rows; i++)
                    {
                        if (iRowCnt == 4)
                        {
                            for (int l = 1; l < 13; l++)
                            {
                                oSheet.Cells[iRowCnt, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.DarkSalmon);
                                oSheet.Cells[iRowCnt, l].Font.color = Color.Black;
                            }
                        }
                        
                        oSheet.Cells[iRowCnt, 1].value = GrdGST[i, "GSTIN/UIN of Recipient"];
                        oSheet.Cells[iRowCnt, 2].value = GrdGST[i, "Invoice Number"];
                        oSheet.Cells[iRowCnt, 3].value = GrdGST[i, "Invoice date"];
                        oSheet.Cells[iRowCnt, 4].value = GrdGST[i, "Invoice Value"];
                        oSheet.Cells[iRowCnt, 5].value = GrdGST[i, "Place Of Supply"];
                        oSheet.Cells[iRowCnt, 6].value = GrdGST[i, "Reverse Charge"];
                        oSheet.Cells[iRowCnt, 7].value = GrdGST[i, "Applicable % of Tax Rate"];
                        oSheet.Cells[iRowCnt, 8].value = GrdGST[i, "Invoice Type"];
                        oSheet.Cells[iRowCnt, 9].value = GrdGST[i, "E-Commerce GSTIN"];
                        oSheet.Cells[iRowCnt, 10].value = GrdGST[i, "Rate"];
                        oSheet.Cells[iRowCnt, 11].value = GrdGST[i, "Taxable Value"];
                        oSheet.Cells[iRowCnt, 12].value = GrdGST[i, "Cess Amount"];

                        iRowCnt = iRowCnt + 1;
                    }
                    //oSheet.get_Range(oSheet.Cells[2, 1], oSheet.Cells[2, 12]).Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                    
                    oWB.Save();
                    oWB.Close();*/
                    #endregion
                    OverrideExcel(path, CmbRptType.Text);
                    MoveFile(path);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Invalid Data",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    Cursor.Current = Cursors.Default;
                }
            }
            else
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdGST.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        public void OverrideExcel(string path, string Type)
        {
            try
            {
                Microsoft.Office.Interop.Excel.Application oXL = null;
                Microsoft.Office.Interop.Excel._Workbook oWB = null;
                Microsoft.Office.Interop.Excel._Worksheet oSheet = null;

                if (Type == "B2B")
                {
                    #region B2B
                    if (GrdGST.Rows > 0)
                    {
                        iRowCnt = 4;                      // ROW AT WHICH PRINT WILL START.

                        oXL = new Microsoft.Office.Interop.Excel.Application();
                        //oWB = oXL.Workbooks.Open("D:\\Harish-Sandbox\\Projects\\Enterprise_V4\\SourceCode\\Enterprise\\ISmart\\bin\\GST\\GSTR-1_33AAAFC0418N1ZS.xls");
                        oWB = oXL.Workbooks.Open(path);
                        oSheet = String.IsNullOrEmpty("b2b") ? (Microsoft.Office.Interop.Excel._Worksheet)oWB.ActiveSheet : (Microsoft.Office.Interop.Excel._Worksheet)oWB.Worksheets["b2b"];

                        oSheet.Rows.Clear();

                        oSheet.Cells[1, 1].value = "Summary For B2B(4)";
                        oSheet.Cells[1, 1].Font.color = Color.White;
                        oSheet.Cells[1, 1].FONT.NAME = "Times New Roman";
                        oSheet.Cells[1, 1].Font.Bold = true;
                        oSheet.Cells[1, 1].Font.Size = 11;

                        oSheet.Cells[1, 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        for (int l = 1; l < 13; l++)
                        {
                            oSheet.Cells[2, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        }

                        for (var i = 0; i < GrdGST.Rows; i++)
                        {
                            if (iRowCnt == 4)
                            {
                                for (int l = 1; l < 13; l++)
                                {
                                    oSheet.Cells[iRowCnt, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.DarkSalmon);
                                    oSheet.Cells[iRowCnt, l].Font.color = Color.Black;
                                }
                            }

                            oSheet.Cells[iRowCnt, 1].value = GrdGST[i, "GSTIN/UIN of Recipient"];
                            oSheet.Cells[iRowCnt, 2].value = GrdGST[i, "Invoice Number"];
                            oSheet.Cells[iRowCnt, 3].value = GrdGST[i, "Invoice date"];
                            oSheet.Cells[iRowCnt, 4].value = GrdGST[i, "Invoice Value"];
                            oSheet.Cells[iRowCnt, 5].value = GrdGST[i, "Place Of Supply"];
                            oSheet.Cells[iRowCnt, 6].value = GrdGST[i, "Reverse Charge"];
                            oSheet.Cells[iRowCnt, 7].value = GrdGST[i, "Applicable % of Tax Rate"];
                            oSheet.Cells[iRowCnt, 8].value = GrdGST[i, "Invoice Type"];
                            oSheet.Cells[iRowCnt, 9].value = GrdGST[i, "E-Commerce GSTIN"];
                            oSheet.Cells[iRowCnt, 10].value = GrdGST[i, "Rate"];
                            oSheet.Cells[iRowCnt, 11].value = GrdGST[i, "Taxable Value"];
                            oSheet.Cells[iRowCnt, 12].value = GrdGST[i, "Cess Amount"];

                            iRowCnt = iRowCnt + 1;
                        }
                        //oSheet.get_Range(oSheet.Cells[2, 1], oSheet.Cells[2, 12]).Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);

                        oWB.Save();
                        oWB.Close();
                    }
                    #endregion
                }
                else if (Type == "exp")
                {
                    #region exp
                    if (GrdGST.Rows > 0)
                    {
                        iRowCnt = 4;                      // ROW AT WHICH PRINT WILL START.

                        oXL = new Microsoft.Office.Interop.Excel.Application();
                        //oWB = oXL.Workbooks.Open("D:\\Harish-Sandbox\\Projects\\Enterprise_V4\\SourceCode\\Enterprise\\ISmart\\bin\\GST\\GSTR-1_33AAAFC0418N1ZS.xls");
                        oWB = oXL.Workbooks.Open(path);
                        oSheet = String.IsNullOrEmpty("exp") ? (Microsoft.Office.Interop.Excel._Worksheet)oWB.ActiveSheet : (Microsoft.Office.Interop.Excel._Worksheet)oWB.Worksheets["exp"];

                        oSheet.Rows.Clear();

                        oSheet.Cells[1, 1].value = "Summary For EXP(6)";
                        oSheet.Cells[1, 1].Font.color = Color.White;
                        oSheet.Cells[1, 1].FONT.NAME = "Times New Roman";
                        oSheet.Cells[1, 1].Font.Bold = true;
                        oSheet.Cells[1, 1].Font.Size = 11;

                        oSheet.Cells[1, 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        for (int l = 1; l < 12; l++)
                        {
                            oSheet.Cells[2, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        }

                        for (var i = 0; i < GrdGST.Rows; i++)
                        {
                            if (iRowCnt == 4)
                            {
                                for (int l = 1; l < 12; l++)
                                {
                                    oSheet.Cells[iRowCnt, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.DarkSalmon);
                                    oSheet.Cells[iRowCnt, l].Font.color = Color.Black;
                                }
                            }

                            oSheet.Cells[iRowCnt, 1].value = GrdGST[i, "Invoice Type"];
                            oSheet.Cells[iRowCnt, 2].value = GrdGST[i, "Invoice Number"];
                            oSheet.Cells[iRowCnt, 3].value = GrdGST[i, "Invoice date"];
                            oSheet.Cells[iRowCnt, 4].value = GrdGST[i, "Invoice Value"];
                            oSheet.Cells[iRowCnt, 5].value = GrdGST[i, "Port Code"];
                            oSheet.Cells[iRowCnt, 6].value = GrdGST[i, "Shipping Bill Number"];
                            oSheet.Cells[iRowCnt, 7].value = GrdGST[i, "Shipping Bill Date"];
                            oSheet.Cells[iRowCnt, 8].value = GrdGST[i, "Applicable % of Tax Rate"];
                            oSheet.Cells[iRowCnt, 9].value = GrdGST[i, "Rate"];
                            oSheet.Cells[iRowCnt, 10].value = GrdGST[i, "Taxable Value"];
                            oSheet.Cells[iRowCnt, 11].value = GrdGST[i, "Cess Amount"];

                            iRowCnt = iRowCnt + 1;
                        }
                        //oSheet.get_Range(oSheet.Cells[2, 1], oSheet.Cells[2, 12]).Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);

                        oWB.Save();
                        oWB.Close();
                    }
                
                    #endregion
                }
                else if (Type == "hsn")
                {
                    #region hsn
                    if (GrdGST.Rows > 0)
                    {
                        iRowCnt = 4;                      // ROW AT WHICH PRINT WILL START.

                        oXL = new Microsoft.Office.Interop.Excel.Application();
                        //oWB = oXL.Workbooks.Open("D:\\Harish-Sandbox\\Projects\\Enterprise_V4\\SourceCode\\Enterprise\\ISmart\\bin\\GST\\GSTR-1_33AAAFC0418N1ZS.xls");
                        oWB = oXL.Workbooks.Open(path);
                        oSheet = String.IsNullOrEmpty("hsn") ? (Microsoft.Office.Interop.Excel._Worksheet)oWB.ActiveSheet : (Microsoft.Office.Interop.Excel._Worksheet)oWB.Worksheets["hsn"];

                        oSheet.Rows.Clear();

                        oSheet.Cells[1, 1].value = "Summary For HSN(12)";
                        oSheet.Cells[1, 1].Font.color = Color.White;
                        oSheet.Cells[1, 1].FONT.NAME = "Times New Roman";
                        oSheet.Cells[1, 1].Font.Bold = true;
                        oSheet.Cells[1, 1].Font.Size = 11;

                        oSheet.Cells[1, 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        for (int l = 1; l < 11; l++)
                        {
                            oSheet.Cells[2, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        }

                        for (var i = 0; i < GrdGST.Rows; i++)
                        {
                            if (iRowCnt == 4)
                            {
                                for (int l = 1; l < 11; l++)
                                {
                                    oSheet.Cells[iRowCnt, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.DarkSalmon);
                                    oSheet.Cells[iRowCnt, l].Font.color = Color.Black;
                                }
                            }

                            oSheet.Cells[iRowCnt, 1].value = GrdGST[i, "HSN"];
                            oSheet.Cells[iRowCnt, 2].value = GrdGST[i, "Description"];
                            oSheet.Cells[iRowCnt, 3].value = GrdGST[i, "UQC"];
                            oSheet.Cells[iRowCnt, 4].value = GrdGST[i, "Total Quantity"];
                            oSheet.Cells[iRowCnt, 5].value = GrdGST[i, "Total Value"];
                            oSheet.Cells[iRowCnt, 6].value = GrdGST[i, "Taxable Value"];
                            oSheet.Cells[iRowCnt, 7].value = GrdGST[i, "Integrated Tax Amount"];
                            oSheet.Cells[iRowCnt, 8].value = GrdGST[i, "Central Tax Amount"];
                            oSheet.Cells[iRowCnt, 9].value = GrdGST[i, "State/UT Tax Amount"];
                            oSheet.Cells[iRowCnt, 10].value = GrdGST[i, "Cess Amount"];
                            //oSheet.Cells[iRowCnt, 11].value = GrdGST[i, "Cess Amount"];

                            iRowCnt = iRowCnt + 1;
                        }
                        //oSheet.get_Range(oSheet.Cells[2, 1], oSheet.Cells[2, 12]).Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);

                        oWB.Save();
                        oWB.Close();
                    }
                

                    #endregion
                }
                else if (Type == "docs")
                {
                    #region docs
                    if (GrdGST.Rows > 0)
                    {
                        iRowCnt = 4;                      // ROW AT WHICH PRINT WILL START.

                        oXL = new Microsoft.Office.Interop.Excel.Application();
                        //oWB = oXL.Workbooks.Open("D:\\Harish-Sandbox\\Projects\\Enterprise_V4\\SourceCode\\Enterprise\\ISmart\\bin\\GST\\GSTR-1_33AAAFC0418N1ZS.xls");
                        oWB = oXL.Workbooks.Open(path);
                        oSheet = String.IsNullOrEmpty("docs") ? (Microsoft.Office.Interop.Excel._Worksheet)oWB.ActiveSheet : (Microsoft.Office.Interop.Excel._Worksheet)oWB.Worksheets["docs"];

                        oSheet.Rows.Clear();

                        oSheet.Cells[1, 1].value = "Summary of documents issued during the tax period (13)";
                        oSheet.Cells[1, 1].Font.color = Color.White;
                        oSheet.Cells[1, 1].FONT.NAME = "Times New Roman";
                        oSheet.Cells[1, 1].Font.Bold = true;
                        oSheet.Cells[1, 1].Font.Size = 11;

                        oSheet.Cells[1, 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        for (int l = 1; l < 6; l++)
                        {
                            oSheet.Cells[2, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);
                        }

                        for (var i = 0; i < GrdGST.Rows; i++)
                        {
                            if (iRowCnt == 4)
                            {
                                for (int l = 1; l < 6; l++)
                                {
                                    oSheet.Cells[iRowCnt, l].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.DarkSalmon);
                                    oSheet.Cells[iRowCnt, l].Font.color = Color.Black;
                                }
                            }

                            oSheet.Cells[iRowCnt, 1].value = GrdGST[i, "Nature of Document"];
                            oSheet.Cells[iRowCnt, 2].value = GrdGST[i, "Sr. No. From"];
                            oSheet.Cells[iRowCnt, 3].value = GrdGST[i, "Sr. No. To"];
                            oSheet.Cells[iRowCnt, 4].value = GrdGST[i, "Total Number"];
                            oSheet.Cells[iRowCnt, 5].value = GrdGST[i, "Cancelled"];
                            iRowCnt = iRowCnt + 1;
                        }
                        //oSheet.get_Range(oSheet.Cells[2, 1], oSheet.Cells[2, 12]).Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue);

                        oWB.Save();
                        oWB.Close();
                    }
                
                    #endregion
                }
                else if (Type == "B2C")
                {
                    #region B2C

                    #endregion
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Invalid Data",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void GenerateJsonFile(DataTable Dt,String Type)
        {
            string JsonString = ConvertDataTableTojSonString(Dt);
            if (!string.IsNullOrEmpty(JsonString))
            {
                string path = Application.StartupPath.Replace(@"\Debug", "") + @"\GST\"+ Type +".json";
                //System.IO.File.WriteAllText(@"D:\path.txt", JsonString);
                System.IO.File.WriteAllText(path, JsonString);
            }
        }
        public String ConvertDataTableTojSonString(DataTable dataTable)
        {
            System.Web.Script.Serialization.JavaScriptSerializer serializer =
                   new System.Web.Script.Serialization.JavaScriptSerializer();

            List<Dictionary<String, Object>> tableRows = new List<Dictionary<String, Object>>();

            Dictionary<String, Object> row;

            foreach (DataRow dr in dataTable.Rows)
            {
                row = new Dictionary<String, Object>();
                foreach (DataColumn col in dataTable.Columns)
                {
                    row.Add(col.ColumnName, dr[col]);
                }
                tableRows.Add(row);
            }
            return serializer.Serialize(tableRows);
        }


        public void MoveFile(string path)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {                
                System.IO.File.Copy(path, sfd.FileName, true);
                //File.Move(path, sfd.FileName);
                MessageBox.Show("File Saved");
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {

        }
    }
}
