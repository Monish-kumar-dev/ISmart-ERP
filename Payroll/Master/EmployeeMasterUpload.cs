using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;
using System.Diagnostics;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.OleDb;

using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;



namespace SWOT_MFG
{
    public partial class EmployeeMasterUpload : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        DataRow DRow1;
        DataRow DRow2;
        DataRow DRow3;
        DataRow DRow4;
        String UplodeFile = "";
        String ErrorResult;
        int Alpha1, Alpha2;
        string FileExtension = "";
        string DrawingPath = "";
        string Approve = "";
        SaveFileDialog SD = new SaveFileDialog();
        public event DataGridViewDataErrorEventHandler DataError;
        int count = 0;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable DtAllocate = new DataTable();

        public EmployeeMasterUpload()
        {
            InitializeComponent();
        }


      

        private void btnExport_Click(object sender, EventArgs e)
        {
            
 
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel Files (*.xls)|*.xls";
            sfd.Title = "Save Excel File";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                string filePath = sfd.FileName;

                // Initialize Excel application
                Excel.Application xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("Excel is not properly installed!");
                    return;
                }

                Excel.Workbook xlWorkbook = xlApp.Workbooks.Add();

                // Step 1: Add a temporary sheet (required to ensure workbook always has at least 1 sheet)
                Excel.Worksheet tempSheet = (Excel.Worksheet)xlWorkbook.Sheets.Add();
                tempSheet.Name = "TempSheet";

                // Step 2: Delete all other default sheets
                foreach (Excel.Worksheet sheet in xlWorkbook.Sheets)
                {
                    if (sheet.Name != "TempSheet")
                    {
                        sheet.Delete();
                    }
                }

                // ===== Sheet 1: EmployeeMaster Details =====
                Excel.Worksheet xlWorksheet1 = (Excel.Worksheet)xlWorkbook.Sheets.Add();
                xlWorksheet1.Name = "EmployeeMaster Details";

                string[] headers1 = {
            "EmployeeCategory","EmployeeType","EmployeeName","SwapCardNo",
            "DepartmentCode","DesignationCode","Gender","DateOfBirth",
            "MaritalSatus","DateOfJoin","InterviewDate","PFNo","ESINo",
            "IDCardNo","BankName","SalaryACNo","IDProfType","IDProfNo",
            "WorkingStatus","NormalWorkingHours","FatherOrHusband","SpouseName",
            "PermtAddress1","PermtAddress2","PermtCity","PermtPincode",
            "PermtState","PermtCountry","PermtPhoneNo","MobileNo1",
            "IFSCNo","BloodGroup","PANCardNo","ShiftCode",
            "StartTime","EndTime","TotalHrs","WorkingLocation"
        };

                for (int i = 0; i < headers1.Length; i++)
                {
                    xlWorksheet1.Cells[1, i + 1] = headers1[i];
                    ((Excel.Range)xlWorksheet1.Cells[1, i + 1]).Font.Bold = true;
                }

                // ===== Sheet 2: Department Details =====
                Excel.Worksheet xlWorksheet2 = (Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                xlWorksheet2.Name = "Department Details";

                string[] headers2 = { "DepartmentCode", "DepartmentName" };

                for (int i = 0; i < headers2.Length; i++)
                {
                    xlWorksheet2.Cells[1, i + 1] = headers2[i];
                    ((Excel.Range)xlWorksheet2.Cells[1, i + 1]).Font.Bold = true;
                }

                // ===== Load data from Business Layer =====
                DataTable dtExcel = BL.SelectEmployeeMaster("", "", "Department");

                // ===== Fill data into Sheet 2 =====
                if (dtExcel != null && dtExcel.Rows.Count > 0)
                {
                    for (int row = 0; row < dtExcel.Rows.Count; row++)
                    {
                        xlWorksheet2.Cells[row + 2, 1] = dtExcel.Rows[row]["DepartmentCode"].ToString();
                        xlWorksheet2.Cells[row + 2, 2] = dtExcel.Rows[row]["DepartmentName"].ToString();
                      
                    }
                }



               /// sheet3 
               /// 

                Excel.Worksheet xlWorksheet3 = (Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                xlWorksheet3.Name = "Designation Details";

                string[] headers3 = { "DesignationCode", "DesignationName","DepartmentCode" };

                for (int i = 0; i < headers3.Length; i++)
                {
                    xlWorksheet3.Cells[1, i + 1] = headers3[i];
                    ((Excel.Range)xlWorksheet3.Cells[1, i + 1]).Font.Bold = true;
                }

                // ===== Load data from Business Layer =====
                DataTable dtExcel1 = BL.SelectEmployeeMaster("", "", "Designation");

                // ===== Fill data into Sheet 2 =====
                if (dtExcel1 != null && dtExcel1.Rows.Count > 0)
                {
                    for (int row = 0; row < dtExcel1.Rows.Count; row++)
                    {
                        xlWorksheet3.Cells[row + 2, 1] = dtExcel1.Rows[row]["DesignationCode"].ToString();
                        xlWorksheet3.Cells[row + 2, 2] = dtExcel1.Rows[row]["DesignationName"].ToString();
                        xlWorksheet3.Cells[row + 2, 3] = dtExcel1.Rows[row]["DepartmentCode"].ToString();
                    }
                }


                ///////////////////////////////////////////////////// sheet 4



                /// sheet3 
                /// 

                //Excel.Worksheet xlWorksheet4 = (Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                //xlWorksheet4.Name = "Shift Details";

                //string[] headers4 = { "ShiftCode", "ShiftName" };

                //for (int i = 0; i < headers4.Length; i++)
                //{
                //    xlWorksheet4.Cells[1, i + 1] = headers4[i];
                //    ((Excel.Range)xlWorksheet4.Cells[1, i + 1]).Font.Bold = true;
                //}

                //// ===== Load data from Business Layer =====
                //DataTable dtExcel2 = BL.SelectEmployeeMaster("", "", "Shift");

                //// ===== Fill data into Sheet 2 =====
                //if (dtExcel2 != null && dtExcel2.Rows.Count > 0)
                //{
                //    for (int row = 0; row < dtExcel2.Rows.Count; row++)
                //    {
                //        xlWorksheet4.Cells[row + 2, 1] = dtExcel2.Rows[row]["ShiftCode"].ToString();
                //        xlWorksheet4.Cells[row + 2, 2] = dtExcel2.Rows[row]["ShiftName"].ToString();
                //    }
                //}

                ///////////////////////

                Excel.Worksheet xlWorksheet4 = (Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                xlWorksheet4.Name = "Shift Details";

                string[] headers4 = { "ShiftCode", "ShiftName" };

                // Set headers and make them bold
                for (int i = 0; i < headers4.Length; i++)
                {
                    xlWorksheet4.Cells[1, i + 1] = headers4[i];
                    ((Excel.Range)xlWorksheet4.Cells[1, i + 1]).Font.Bold = true;
                }

                // ===== Load data from Business Layer =====
                DataTable dtExcel2 = BL.SelectEmployeeMaster("", "", "Shift");

                // ===== Fill data into Sheet 2 =====
                if (dtExcel2 != null && dtExcel2.Rows.Count > 0)
                {
                    for (int row = 0; row < dtExcel2.Rows.Count; row++)
                    {
                        // Set ShiftCode with leading zeros preserved
                        Excel.Range shiftCodeCell = (Excel.Range)xlWorksheet4.Cells[row + 2, 1];
                        shiftCodeCell.NumberFormat = "@"; // Set cell format to Text
                        shiftCodeCell.Value2 = dtExcel2.Rows[row]["ShiftCode"].ToString();

                        // ShiftName (assumed to be normal string)
                        xlWorksheet4.Cells[row + 2, 2] = dtExcel2.Rows[row]["ShiftName"].ToString();
                    }
                }




                // ===== Step 3: Delete temporary sheet after adding your own =====
                foreach (Excel.Worksheet sheet in xlWorkbook.Sheets)
                {
                    if (sheet.Name == "TempSheet")
                    {
                        sheet.Delete();
                        break;
                    }
                }

                // ===== Save and close =====
                xlWorkbook.SaveAs(filePath);
                xlWorkbook.Close(false);
                xlApp.Quit();

                // Release COM objects
                ReleaseObject(xlWorksheet1);
                ReleaseObject(xlWorksheet2);
                ReleaseObject(xlWorksheet3);
                ReleaseObject(xlWorksheet4);
                ReleaseObject(xlWorkbook);
                ReleaseObject(xlApp);

                // Open the file
                System.Diagnostics.Process.Start(filePath);
            }

  
        }


        private void ReleaseObject(object obj)
        {
            try
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(obj);
                obj = null;
            }
            catch
            {
                obj = null;
            }
            finally
            {
                GC.Collect();
            }
        }

        private void ItemMasterUpload_Load(object sender, EventArgs e)
        {
            GrdInv.DataSource = null;
            GrdInv.Rows = 1;
            GrdInv.Cols = 6;

            GrdInv[0, 0] = "SwapCardNo";
            GrdInv[0, 1] = "EmployeeCode";
            GrdInv[0, 2] = "EmployeeName";
            GrdInv[0, 3] = "DepartmentCode";
            GrdInv[0, 4] = "Gender";
            GrdInv[0, 5] = "MaritalSatus";






            GrdInv.set_ColWidth(0, 200);
            GrdInv.set_ColWidth(1, 100);
            GrdInv.set_ColWidth(2, 150);
            GrdInv.set_ColWidth(3, 200);
            GrdInv.set_ColWidth(4, 150);
            GrdInv.set_ColWidth(5, 150);
        }





        private void button1_Click(object sender, EventArgs e)
        {



            try
            {
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SWTxtLockedFalse(this);
                OpenFileDialog openFileDialog1 = new OpenFileDialog();
                openFileDialog1.Title = "Select a File";
                openFileDialog1.FileName = "";
                openFileDialog1.Filter = "Excel files|*.xls;*.xlsx";
                String ChosenFile = "";
                if (openFileDialog1.ShowDialog() == DialogResult.OK)
                {
                    ChosenFile = openFileDialog1.FileName;
                }
                if (ChosenFile == String.Empty)
                {
                    return;
                }
                txtfileuploadDt.Text = ChosenFile.ToString();

                txtfileuploadDt.Enabled = false;
                txtfileuploadDt.ReadOnly = true;

                DataTable dt = new DataTable();
             //   dt = BL.SelectItemDetailsupload("", "delete", "", "", "", "", "", DtAllocate);

                dt = BL.SelectItemDetailsupload("", "delete", "", "", "", "", "", DtAllocate);


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Btndownload_Click(object sender, EventArgs e)
        {
            
                if (txtfileuploadDt.Text != "")
                {
                    string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
                    if (Ext == ".xls" || Ext == ".xlsx")
                    {

                        String Path = Convert.ToString(txtfileuploadDt.Text);
                        string item = Convert.ToString(textBox1.Text);
                        FileCopy(Path, item);
                        FillGridFromExcelSheet(Path, Ext, "yes");
                     //   FillGridWithExcelData(Path);
                        txtfileuploadDt.Text = Convert.ToString(UplodeFile);

                 
                            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                      
                        //txtfileuploadDt.Clear();
                    }
                    else
                    {
                        MessageBox.Show("Please upload valid Excel File");
                        c1FlexGridClassic1.DataSource = null;
                    }
                }
                else
                {
                    MessageBox.Show("Please upload Excel File");
                    c1FlexGridClassic1.DataSource = null;
                    //GrdUpload.DataBind();
                }
            
        }


        //private DataTable LoadExcelToDataTable(string filePath, string sheetName)
        //{
        //    DataTable dt = new DataTable();
        //    string fileExt = Path.GetExtension(filePath);

        //    // Choose correct OLEDB connection based on file type
        //    string connString = fileExt.ToLower() == ".xls"
        //        ? "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + filePath + ";Extended Properties='Excel 8.0;HDR=YES;IMEX=1;'"
        //        : "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + filePath + ";Extended Properties='Excel 12.0 Xml;HDR=YES;IMEX=1;'";

        //    using (OleDbConnection conn = new OleDbConnection(connString))
        //    {
        //        try
        //        {
        //            conn.Open();
        //            string query = string.Format("SELECT * FROM [{0}$]", sheetName); // ✅ Fix: Use string.Format()
        //            OleDbDataAdapter da = new OleDbDataAdapter(query, conn);
        //            da.Fill(dt);
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show("Error reading Excel: " + ex.Message);
        //            return null;
        //        }
        //    }
        //    return dt;
        //}

        //private void FillGridWithExcelData(string filePath)
        //{
        //    string sheetName = "EmployeeMaster Details"; // Change if needed
        //    DataTable dtExcel = LoadExcelToDataTable(filePath, sheetName);

        //    if (dtExcel != null && dtExcel.Rows.Count > 0)
        //    {
        //        // Ensure DataGridView has columns matching Excel column names
        //        GrdStkOpen.Rows.Clear();

        //        foreach (DataRow row in dtExcel.Rows)
        //        {
        //            int rowIndex = GrdStkOpen.Rows.Add(); // Add new row to DataGridView

        //            // Dynamically assign values based on column names
           
        //            GrdStkOpen.Rows[rowIndex].Cells["EmployeeCategory"].Value = row["EmployeeCategory"].ToString();
        //            GrdStkOpen.Rows[rowIndex].Cells["DateOfJoin"].Value = row["DateOfJoin"].ToString();
     

        //        }
        //    }
        //    else
        //    {
        //        MessageBox.Show("No data found in the Excel file.");
        //    }
        //}

        private void FillGridFromExcelSheet(string FilePath, string ext, string isHader)
        {


            ///////////////////////////////////////



            GrdGrnSumm1.Visible = false;
            GrdGrnSumm1.DataSource = null;

            string connectionString = "";
            if (ext == ".xls")
            {
                // For Excel 97-03
                connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            else if (ext == ".xlsx")
            {
                // For Excel 07 and greater
                connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }

            connectionString = string.Format(connectionString, FilePath, isHader);
            OleDbConnection conn = new OleDbConnection(connectionString);
            OleDbCommand cmd = new OleDbCommand();
            OleDbDataAdapter dataAdapter = new OleDbDataAdapter();
            DataTable DT = new DataTable();
            cmd.Connection = conn;

            // --- Use the known sheet name ---
            string sheetName = "EmployeeMaster Details$"; // Note the $ is required for OleDb to recognize it as a sheet

            try
            {
                conn.Open();

                // 🐞 DEBUG: List all column names to ensure correct "Date of Joining"
                DataTable schemaTable = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Columns, new object[] { null, null, sheetName, null });
                Console.WriteLine("Excel Columns:");
                foreach (DataRow row in schemaTable.Rows)
                {
                    Console.WriteLine(row["COLUMN_NAME"].ToString());
                }

                cmd.CommandText = "SELECT * FROM [" + sheetName + "] ORDER BY [DateOfJoin] ASC"; // Adjust column name if needed
                dataAdapter.SelectCommand = cmd;
                dataAdapter.Fill(DT);
                conn.Close();




            GrdGrnSumm1.Cols.Count = 93;
            GrdGrnSumm1.Rows.Count = 1;


            if (DT.Rows.Count > 0)
            {

                GrdGrnSumm1[0, 0] = "EmployeeCategory";
                GrdGrnSumm1[0, 1] = "EmployeeType";
                GrdGrnSumm1[0, 2] = "EmployeeCode";
                GrdGrnSumm1[0, 3] = "EmployeeName";
                GrdGrnSumm1[0, 4] = "IncNo";
                GrdGrnSumm1[0, 5] = "DepartmentCode";
                GrdGrnSumm1[0, 6] = "DesignationCode";
                GrdGrnSumm1[0, 7] = "Gender";
                GrdGrnSumm1[0, 8] = "DateOfBirth";
                GrdGrnSumm1[0, 9] = "MaritalSatus";
                GrdGrnSumm1[0, 10] = "DateOfJoin";
                GrdGrnSumm1[0, 11] = "DateOfConfirm";
                GrdGrnSumm1[0, 12] = "InterviewDate";
                GrdGrnSumm1[0, 13] = "PFNo";
                GrdGrnSumm1[0, 14] = "ESINo";
                GrdGrnSumm1[0, 15] = "CostCenter";
                GrdGrnSumm1[0, 16] = "IDCardNo";
                GrdGrnSumm1[0, 17] = "SwapCardNo";
                GrdGrnSumm1[0, 18] = "BankName";
                GrdGrnSumm1[0, 19] = "SalaryACNo";
                GrdGrnSumm1[0, 20] = "IDProfType";
                GrdGrnSumm1[0, 21] = "IDProfNo";
                GrdGrnSumm1[0, 22] = "WorkingStatus";
                GrdGrnSumm1[0, 23] = "NormalWorkingHours";
                GrdGrnSumm1[0, 24] = "DateOfResign";
                GrdGrnSumm1[0, 25] = "SaturdayHoliday";
                GrdGrnSumm1[0, 26] = "FirstInLastOut";
                GrdGrnSumm1[0, 27] = "DailyTimeSheet";
                GrdGrnSumm1[0, 28] = "Present";
                GrdGrnSumm1[0, 29] = "LateCount";
                GrdGrnSumm1[0, 30] = "FatherOrHusband";
                GrdGrnSumm1[0, 31] = "SpouseName";
                GrdGrnSumm1[0, 32] = "TempAddress1";
                GrdGrnSumm1[0, 33] = "TempAddress2";
                GrdGrnSumm1[0, 34] = "TempCity";
                GrdGrnSumm1[0, 35] = "TempPincode";
                GrdGrnSumm1[0, 36] = "TempState";
                GrdGrnSumm1[0, 37] = "TempCountry";
                GrdGrnSumm1[0, 38] = "TempPhoneNo";
                GrdGrnSumm1[0, 39] = "PermtAddress1";
                GrdGrnSumm1[0, 40] = "PermtAddress2";
                GrdGrnSumm1[0, 41] = "PermtCity";
                GrdGrnSumm1[0, 42] = "PermtPincode";
                GrdGrnSumm1[0, 43] = "PermtState";
                GrdGrnSumm1[0, 44] = "PermtCountry";
                GrdGrnSumm1[0, 45] = "PermtPhoneNo";
                GrdGrnSumm1[0, 46] = "ImagePath";
                GrdGrnSumm1[0, 47] = "MobileNo1";
                GrdGrnSumm1[0, 48] = "Email1";
                GrdGrnSumm1[0, 49] = "MobileNo2";
                GrdGrnSumm1[0, 50] = "Email2";
                GrdGrnSumm1[0, 51] = "PreviousExperiencedYear";
                GrdGrnSumm1[0, 52] = "PreviousExperiencedMonth";
                GrdGrnSumm1[0, 53] = "CurrentExperiencedYear";
                GrdGrnSumm1[0, 54] = "CurrentExperiencedMonth";
                GrdGrnSumm1[0, 55] = "ExperiencedYear";
                GrdGrnSumm1[0, 56] = "ExperiencedMonth";
                GrdGrnSumm1[0, 57] = "UserId";
                GrdGrnSumm1[0, 58] = "EntryDate";
                GrdGrnSumm1[0, 59] = "ModifiedBy";
                GrdGrnSumm1[0, 60] = "ModifiedDate";
                GrdGrnSumm1[0, 61] = "OTRate";
                GrdGrnSumm1[0, 62] = "OT";
                GrdGrnSumm1[0, 63] = "RevFlag";
                GrdGrnSumm1[0, 64] = "RevNo";
                GrdGrnSumm1[0, 65] = "RevDate";
                GrdGrnSumm1[0, 66] = "IFSCNo";
                GrdGrnSumm1[0, 67] = "BloodGroup";
                GrdGrnSumm1[0, 68] = "PANCardNo";
                GrdGrnSumm1[0, 69] = "LocationCode";
                GrdGrnSumm1[0, 70] = "SaturdayWorkingday";
                GrdGrnSumm1[0, 71] = "ShiftCode";
                GrdGrnSumm1[0, 72] = "StartTime";
                GrdGrnSumm1[0, 73] = "EndTime";
                GrdGrnSumm1[0, 74] = "TotalHrs";
                GrdGrnSumm1[0, 75] = "UANNO";
                GrdGrnSumm1[0, 76] = "BranchName";
                GrdGrnSumm1[0, 77] = "ContractCode";
                GrdGrnSumm1[0, 78] = "WorkingLocation";
                GrdGrnSumm1[0, 79] = "LunchApplicable";
                GrdGrnSumm1[0, 80] = "OTDivisible";
                GrdGrnSumm1[0, 81] = "OTType";
                GrdGrnSumm1[0, 82] = "RotationalShift";
                GrdGrnSumm1[0, 83] = "OutStationEmployee";
                GrdGrnSumm1[0, 84] = "PFReq";
                GrdGrnSumm1[0, 85] = "ESIReq";
                GrdGrnSumm1[0, 86] = "AllDayWorking";
                GrdGrnSumm1[0, 87] = "Id";
                GrdGrnSumm1[0, 88] = "BusinessVertical";
                GrdGrnSumm1[0, 89] = "ReportTo";
                GrdGrnSumm1[0, 90] = "EmpSkill";
                GrdGrnSumm1[0, 91] = "filepath";
                GrdGrnSumm1[0, 92] = "Imagepath1";

                int j = 0;

                for (int i = 1; i <= DT.Rows.Count; i++)
                {

                    GrdGrnSumm1.Rows.Add();
                    GrdGrnSumm1[i, 0] = DT.Rows[j]["EmployeeCategory"];
                    GrdGrnSumm1[i, 1] = DT.Rows[j]["EmployeeType"];
                 //   GrdGrnSumm1[i, 2] = DT.Rows[j]["EmployeeCode"];
                    GrdGrnSumm1[i, 3] = DT.Rows[j]["EmployeeName"];

                    GrdGrnSumm1[i, 5] = DT.Rows[j]["DepartmentCode"];

                    GrdGrnSumm1[i, 6] = DT.Rows[j]["DesignationCode"];

                    GrdGrnSumm1[i, 10] = DT.Rows[j]["DateOfJoin"];

                    Alpha1 = 0;
                    Alpha2 = 0;
                    string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                    String Albhapet2 = Convert.ToString(alpha[Alpha2]);
                    String Albhapet1 = Convert.ToString(alpha[Alpha1]);

                    DataTable dt = new DataTable();

                    string TmpStr;
                    string TmpInc, OperationCode, GroupCode = "";


                    string DepartmentCode = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentCode", Convert.ToString(DT.Rows[j]["DepartmentCode"]));

                    string DesignationCode = SW.SWGet_Name("DesignationCode", "Tbl_DesignationMaster", "DesignationCode", Convert.ToString(DT.Rows[j]["DesignationCode"]));


                    if (DepartmentCode == "")
                    {
                        MessageBox.Show("Create DepartmentCode");

                        GrdGrnSumm1.Clear();
                        return;
                    }

                    else if (DesignationCode == "")
                    {
                        MessageBox.Show("Create DesignationCode");

                        GrdGrnSumm1.Clear();
                        return;

                    }


                    else
                    {


                        if (i == 1)
                        {


                            if (GrdGrnSumm1[i, 1] == "CONTRACT")
                            {


                                String str1, TmpStr1, StrTmpInc;
                                SqlConnection con;
                                con = SW.SwotConnection();
                                con.Open();
                                str1 = "Select MAX(incNo) EmployeeCode From Tbl_EmployeeMaster where EmployeeType='CONTRACT' and contractCode='" + 1 + "' "; // and dateofjoin = Case When DateOfBirth='' Then '01/01/1900' Else CONVERT(datetime,'" + GrdGrnSumm1[i, 10] + "',103)End ";
                                SqlCommand cmd1 = new SqlCommand(str1, con);
                                SqlDataReader dr = cmd1.ExecuteReader();
                                while (dr.Read())
                                {
                                    TmpStr1 = dr["EmployeeCode"].ToString();
                                    if (TmpStr1 == "0" || TmpStr1 == "" || TmpStr1 == null)
                                    {
                                        StrTmpInc = Convert.ToString(string.Format("{0:D4}", 1));

                                        String EmpCode = "C" + GrdGrnSumm1[i, 0] + Convert.ToString(string.Format("{0:D4}", 1));
                                        GrdGrnSumm1[i, 2] = EmpCode.ToString();


                                        //    dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);


                                        string employeecode = SW.SWGet_Name("employeecode", "Tbl_EmployeeMaster", "employeecode", Convert.ToString(GrdGrnSumm1[i, 2]));

                                        if (employeecode == EmpCode.ToString())
                                        {
                                            // string incno = SW.SWGetMaxCode("Tbl_EmployeeMaster", "", "", "", "", "");

                                            int _intIncNo = SW.SWGetMaxCode("Tbl_EmployeeMaster", "IncNo", "", "", "", "");
                                            TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));


                                            StrTmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpInc)));
                                            String EmpCode1 = "C" + "" + Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpInc)));
                                            GrdGrnSumm1[i, 2] = EmpCode1.ToString();

                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        }

                                        else
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D4}", 1));

                                            String EmpCode1 = "C" + GrdGrnSumm1[i, 0] + Convert.ToString(string.Format("{0:D4}", 1));
                                            GrdGrnSumm1[i, 2] = EmpCode1.ToString();


                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        }

                                    }
                                    else
                                    {
                                        StrTmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr1)));
                                        String EmpCode = "C" + GrdGrnSumm1[i, 0] + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                        GrdGrnSumm1[i, 2] = EmpCode.ToString();


                                        dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                    }
                                }
                                dr.Close();
                                con.Close();

                            }


                            else
                            {
                                String str1, TmpStr1, StrTmpInc;
                                SqlConnection con;
                                con = SW.SwotConnection();
                                con.Open();
                                str1 = "Select MAX(IncNo) as EmployeeCode From Tbl_EmployeeMaster where EmployeeType!='CONTRACT'"; // and dateofjoin = Case When DateOfBirth='' Then '01/01/1900' Else CONVERT(datetime,'"+ GrdGrnSumm1[i, 10] + "',103)End ";
                                SqlCommand cmd1 = new SqlCommand(str1, con);
                                SqlDataReader dr = cmd1.ExecuteReader();
                                while (dr.Read())
                                {
                                    TmpStr1 = dr["EmployeeCode"].ToString();
                                    if (TmpStr1 == "0" || TmpStr1 == "" || TmpStr1 == null)
                                    {
                                        StrTmpInc = "0001";
                                        String EmpCode = "M0001";
                                        GrdGrnSumm1[i, 2] = EmpCode.ToString();

                                        //  dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        string employeecode = SW.SWGet_Name("employeecode", "Tbl_EmployeeMaster", "employeecode", Convert.ToString(GrdGrnSumm1[i, 2]));

                                        if (employeecode == EmpCode.ToString())
                                        {
                                            // string incno = SW.SWGetMaxCode("Tbl_EmployeeMaster", "", "", "", "", "");

                                            int _intIncNo = SW.SWGetMaxCode("Tbl_EmployeeMaster", "IncNo", "", "", "", "");
                                            TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));


                                            StrTmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpInc)));
                                            String EmpCode1 = "M" + "" + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpInc)));
                                            GrdGrnSumm1[i, 2] = EmpCode1.ToString();

                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        }

                                        else
                                        {
                                            StrTmpInc = "0001";
                                            String EmpCode1 = "M0001";
                                            GrdGrnSumm1[i, 2] = EmpCode1.ToString();

                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        }
                                    }
                                    else
                                    {
                                        StrTmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                        String EmpCode = "M" + "" + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                        GrdGrnSumm1[i, 2] = EmpCode.ToString();

                                        dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                    }
                                }
                                dr.Close();
                                con.Close();
                            }


                        }

                        else
                        {

                            string incno = SW.SWGet_NameTwo("incno", "tbl_Masteruploadnew", "EmployeeType", Convert.ToString(GrdGrnSumm1[i, 1]), "employeecode", Convert.ToString(GrdGrnSumm1[i, 2])); 

                            if (incno == "")
                            {

                                if (GrdGrnSumm1[i, 0] == "CONTRACT")
                                {
                                    String str1, TmpStr1, StrTmpInc;
                                    SqlConnection con;
                                    con = SW.SwotConnection();
                                    con.Open();
                                    str1 = "Select MAX(incNo) EmployeeCode From Tbl_EmployeeMaster where EmployeeType='CONTRACT' and contractCode='" + 1 + "' " ; // and dateofjoin = Case When DateOfBirth='' Then '01/01/1900' Else CONVERT(datetime,'" + GrdGrnSumm1[i, 10] + "',103)End ";
                                    SqlCommand cmd1 = new SqlCommand(str1, con);
                                    SqlDataReader dr = cmd1.ExecuteReader();
                                    while (dr.Read())
                                    {
                                        TmpStr1 = dr["EmployeeCode"].ToString();
                                        if (TmpStr1 == "0" || TmpStr1 == "" || TmpStr1 == null)
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D4}", 1));

                                            String EmpCode = "C" + GrdGrnSumm1[i, 0] + Convert.ToString(string.Format("{0:D4}", 1));
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();


                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);


                                        }
                                        else
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr1) + 1));
                                            String EmpCode = "C" + GrdGrnSumm1[i, 0] + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();


                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        }
                                    }
                                    dr.Close();
                                    con.Close();


                                }


                                else
                                {
                                    String str1, TmpStr1, StrTmpInc;
                                    SqlConnection con;
                                    con = SW.SwotConnection();
                                    con.Open();
                                    str1 = "Select MAX(IncNo) as EmployeeCode From Tbl_EmployeeMaster where EmployeeType!='CONTRACT' "; // and dateofjoin = Case When DateOfBirth='' Then '01/01/1900' Else CONVERT(datetime,'" + GrdGrnSumm1[i, 10] + "',103)End ";
                                    SqlCommand cmd1 = new SqlCommand(str1, con);
                                    SqlDataReader dr = cmd1.ExecuteReader();
                                    while (dr.Read())
                                    {
                                        TmpStr1 = dr["EmployeeCode"].ToString();
                                        if (TmpStr1 == "0" || TmpStr1 == "" || TmpStr1 == null)
                                        {
                                            StrTmpInc = "0001";
                                            String EmpCode = "M0001";
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();

                                           dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                            

                                        }
                                        else
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                            String EmpCode = "M" + "" + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();

                                           dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        }
                                    }
                                    dr.Close();
                                    con.Close();
                                }

                            }


                            else
                            {

                                if (GrdGrnSumm1[i, 0] == "CONTRACT")
                                {


                                    String str1, TmpStr1, StrTmpInc;
                                    SqlConnection con;
                                    con = SW.SwotConnection();
                                    con.Open();
                                    str1 = "Select MAX(incNo) EmployeeCode From tbl_Masteruploadnew where EmployeeType='CONTRACT' and contractCode='" + 1 + "'" ; // and dateofjoin = Case When DateOfBirth='' Then '01/01/1900' Else CONVERT(datetime,'" + GrdGrnSumm1[i, 10] + "',103)End ";
                                    SqlCommand cmd1 = new SqlCommand(str1, con);
                                    SqlDataReader dr = cmd1.ExecuteReader();
                                    while (dr.Read())
                                    {
                                        TmpStr1 = dr["EmployeeCode"].ToString();
                                        if (TmpStr1 == "0" || TmpStr1 == "" || TmpStr1 == null)
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D4}", 1));

                                            String EmpCode = "C" + GrdGrnSumm1[i, 0] + Convert.ToString(string.Format("{0:D4}", 1));
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();


                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);


                                        }
                                        else
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr1) + 1));
                                            String EmpCode = "C" + GrdGrnSumm1[i, 0] + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();


                                            dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                        }
                                    }
                                    dr.Close();
                                    con.Close();


                                }


                                else
                                {
                                    String str1, TmpStr1, StrTmpInc;
                                    SqlConnection con;
                                    con = SW.SwotConnection();
                                    con.Open();
                                    str1 = "Select MAX(IncNo) as EmployeeCode From tbl_Masteruploadnew where EmployeeType!='CONTRACT' "  ; // and dateofjoin = Case When DateOfBirth='' Then '01/01/1900' Else CONVERT(datetime,'" + GrdGrnSumm1[i, 10] + "',103)End ";
                                    SqlCommand cmd1 = new SqlCommand(str1, con);
                                    SqlDataReader dr = cmd1.ExecuteReader();
                                    while (dr.Read())
                                    {
                                        TmpStr1 = dr["EmployeeCode"].ToString();
                                        if (TmpStr1 == "0" || TmpStr1 == "" || TmpStr1 == null)
                                        {
                                            StrTmpInc = "0001";
                                            String EmpCode = "M0001";
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();

                                     dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);


                                        }
                                        else
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                            String EmpCode = "M" + "" + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr1) + 1));
                                            GrdGrnSumm1[i, 2] = EmpCode.ToString();

                                           dt = BL.SelectItemDetailsupload(Convert.ToString(GrdGrnSumm1[i, 2]), "Codenew1", "", StrTmpInc, Convert.ToString(GrdGrnSumm1[i, 1]), Convert.ToString(GrdGrnSumm1[i, 10]), "", DtAllocate);

                                           

                                        }
                                    }
                                    dr.Close();
                                    con.Close();
                                }


                            }
                        }



                    }



                    GrdGrnSumm1[i, 7] = DT.Rows[j]["Gender"];

                    GrdGrnSumm1[i, 8] = DT.Rows[j]["DateOfBirth"];


                    GrdGrnSumm1[i, 9] = DT.Rows[j]["MaritalSatus"];


                    GrdGrnSumm1[i, 11] = "";

                    GrdGrnSumm1[i, 12] = DT.Rows[j]["InterviewDate"];


                    string incno1 = SW.SWGet_Name("incno", "tbl_Masteruploadnew", "employeecode", Convert.ToString(GrdGrnSumm1[i, 2]));

                    GrdGrnSumm1[i, 4] = incno1;


                    GrdGrnSumm1[i, 13] = DT.Rows[j]["PFNo"]; 
  
                    //SWOT_MFG.MdlAuto.StrUserName;


                    GrdGrnSumm1[i, 14] = DT.Rows[j]["ESINo"]; 

                    GrdGrnSumm1[i, 15] = "";

                    GrdGrnSumm1[i, 16] = DT.Rows[j]["IDCardNo"];     //SW.SWDateNow().ToString();

                    GrdGrnSumm1[i, 17] = DT.Rows[j]["SwapCardNo"];   

                    GrdGrnSumm1[i, 18] = DT.Rows[j]["BankName"];

                    GrdGrnSumm1[i, 19] = DT.Rows[j]["SalaryACNo"];

                    GrdGrnSumm1[i, 20] = DT.Rows[j]["IDProfType"];

                    GrdGrnSumm1[i, 21] = DT.Rows[j]["IDProfNo"];

                    GrdGrnSumm1[i, 22] = "Active";  //DT.Rows[j]["WorkingStatus"];


                    GrdGrnSumm1[i, 23] = DT.Rows[j]["NormalWorkingHours"];  
  
                    
                 //   Convert.ToString(GrdGrnSumm1[i, 2]);
                    GrdGrnSumm1[i, 24] = "";

                    GrdGrnSumm1[i, 25] = "";

                    GrdGrnSumm1[i, 26] = "";
                    GrdGrnSumm1[i, 27] = "";
                    GrdGrnSumm1[i, 28] = "";
                    GrdGrnSumm1[i, 29] = "";


                    GrdGrnSumm1[i, 30] = DT.Rows[j]["FatherOrHusband"];

                    GrdGrnSumm1[i, 31] = DT.Rows[j]["SpouseName"];   

                    GrdGrnSumm1[i, 32] = "";
                    GrdGrnSumm1[i, 33] = "";
                    GrdGrnSumm1[i, 34] = "";
                    GrdGrnSumm1[i, 35] = "";
                    GrdGrnSumm1[i, 36] = "";
                    GrdGrnSumm1[i, 37] = "";
                    GrdGrnSumm1[i, 38] = "";


                    GrdGrnSumm1[i, 39] = DT.Rows[j]["PermtAddress1"];
                    GrdGrnSumm1[i, 40] = DT.Rows[j]["PermtAddress2"];
                    GrdGrnSumm1[i, 41] = DT.Rows[j]["PermtCity"];
                    GrdGrnSumm1[i, 42] = DT.Rows[j]["PermtPincode"];
                    GrdGrnSumm1[i, 43] = DT.Rows[j]["PermtState"];
                    GrdGrnSumm1[i, 44] = DT.Rows[j]["PermtCountry"];
                    GrdGrnSumm1[i, 45] = DT.Rows[j]["PermtPhoneNo"]; 

                    GrdGrnSumm1[i, 46] = "";

                    if (DT.Rows[j]["MobileNo1"] != "")
                    {

                        GrdGrnSumm1[i, 47] = DT.Rows[j]["MobileNo1"];
                    }

                    else
                    {
                        GrdGrnSumm1[i, 47] = "0000000000";
                    }

                    GrdGrnSumm1[i, 48] = "";
                    GrdGrnSumm1[i, 49] = "";
                    GrdGrnSumm1[i, 50] = "0";
                    GrdGrnSumm1[i, 51] = "0";
                    GrdGrnSumm1[i, 52] = "1";

                    GrdGrnSumm1[i, 53] = "";
                    GrdGrnSumm1[i, 54] = "";
                    GrdGrnSumm1[i, 55] = "";
                    GrdGrnSumm1[i, 56] = "";

                    GrdGrnSumm1[i, 57] = SWOT_MFG.MdlAuto.StrUserName;

                    GrdGrnSumm1[i, 58] = SW.SWDateNow().ToString();

                    GrdGrnSumm1[i, 59] = "";
                    GrdGrnSumm1[i, 60] = "";
                    GrdGrnSumm1[i, 61] = "0";
                    GrdGrnSumm1[i, 62] = "0";
                    GrdGrnSumm1[i, 63] = "";
                    GrdGrnSumm1[i, 64] = "";
                    GrdGrnSumm1[i, 65] = "";

                    GrdGrnSumm1[i, 66] = DT.Rows[j]["IFSCNo"];

                    GrdGrnSumm1[i, 67] = DT.Rows[j]["BloodGroup"];

                    GrdGrnSumm1[i, 68] = DT.Rows[j]["PANCardNo"];   

                    GrdGrnSumm1[i, 69] = "";
                    GrdGrnSumm1[i, 70] = "";

                    GrdGrnSumm1[i, 71] = DT.Rows[j]["ShiftCode"];

                    GrdGrnSumm1[i, 72] = DT.Rows[j]["StartTime"];
                    GrdGrnSumm1[i, 73] = DT.Rows[j]["EndTime"];


                    GrdGrnSumm1[i, 74] = "";

                    GrdGrnSumm1[i, 75] = "";
                    GrdGrnSumm1[i, 76] = "";
                    GrdGrnSumm1[i, 77] = "";
                    GrdGrnSumm1[i, 78] = DT.Rows[j]["WorkingLocation"];
                    GrdGrnSumm1[i, 79] = "";

                    GrdGrnSumm1[i, 80] = "";


                    GrdGrnSumm1[i, 81] = "";

                    GrdGrnSumm1[i, 82] = "";
                    GrdGrnSumm1[i, 83] = "";
                    GrdGrnSumm1[i, 84] = "";
                    GrdGrnSumm1[i, 85] = "";
                    GrdGrnSumm1[i, 86] = "";
                    GrdGrnSumm1[i, 87] = "";

                    GrdGrnSumm1[i, 88] = "";

                    GrdGrnSumm1[i, 89] = "";
                    GrdGrnSumm1[i, 90] = "";

                    GrdGrnSumm1[i, 91] = "";
                    GrdGrnSumm1[i, 92] = "";

                 
                    j++;

                }


            }


            // Bind to grid
            //GrdGrnSumm1.DataSource = DT;

            GrdGrnSumm1.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                if (conn.State == ConnectionState.Open)
                    conn.Close();
            }


        }





        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInsNo.Text + "-" + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("EmployeeCategory", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeType", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
            DtData.Columns.Add(new DataColumn("IncNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Gender", typeof(string)));
            DtData.Columns.Add(new DataColumn("DateOfBirth", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaritalSatus", typeof(string)));
            DtData.Columns.Add(new DataColumn("DateOfJoin", typeof(string)));
            DtData.Columns.Add(new DataColumn("DateOfConfirm", typeof(string)));
            DtData.Columns.Add(new DataColumn("InterviewDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PFNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ESINo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CostCenter", typeof(string)));
            DtData.Columns.Add(new DataColumn("IDCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SwapCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BankName", typeof(string)));
            DtData.Columns.Add(new DataColumn("SalaryACNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("IDProfType", typeof(string)));
            DtData.Columns.Add(new DataColumn("IDProfNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("WorkingStatus", typeof(string)));
            DtData.Columns.Add(new DataColumn("NormalWorkingHours", typeof(string)));
            DtData.Columns.Add(new DataColumn("DateOfResign", typeof(string)));
            DtData.Columns.Add(new DataColumn("SaturdayHoliday", typeof(string)));
            DtData.Columns.Add(new DataColumn("FirstInLastOut", typeof(string)));
            DtData.Columns.Add(new DataColumn("DailyTimeSheet", typeof(string)));
            DtData.Columns.Add(new DataColumn("Present", typeof(string)));
            DtData.Columns.Add(new DataColumn("LateCount", typeof(string)));
            DtData.Columns.Add(new DataColumn("FatherOrHusband", typeof(string)));
            DtData.Columns.Add(new DataColumn("SpouseName", typeof(string)));
            DtData.Columns.Add(new DataColumn("TempAddress1", typeof(string)));
            DtData.Columns.Add(new DataColumn("TempAddress2", typeof(string)));
            DtData.Columns.Add(new DataColumn("TempCity", typeof(string)));
            DtData.Columns.Add(new DataColumn("TempPincode", typeof(string)));
            DtData.Columns.Add(new DataColumn("TempState", typeof(string)));
            DtData.Columns.Add(new DataColumn("TempCountry", typeof(string)));
            DtData.Columns.Add(new DataColumn("TempPhoneNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PermtAddress1", typeof(string)));
            DtData.Columns.Add(new DataColumn("PermtAddress2", typeof(string)));
            DtData.Columns.Add(new DataColumn("PermtCity", typeof(string)));
            DtData.Columns.Add(new DataColumn("PermtPincode", typeof(string)));
            DtData.Columns.Add(new DataColumn("PermtState", typeof(string)));
            DtData.Columns.Add(new DataColumn("PermtCountry", typeof(string)));
            DtData.Columns.Add(new DataColumn("PermtPhoneNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ImagePath", typeof(string)));
            DtData.Columns.Add(new DataColumn("MobileNo1", typeof(string)));
            DtData.Columns.Add(new DataColumn("Email1", typeof(string)));
            DtData.Columns.Add(new DataColumn("MobileNo2", typeof(string)));
            DtData.Columns.Add(new DataColumn("Email2", typeof(string)));
            DtData.Columns.Add(new DataColumn("PreviousExperiencedYear", typeof(string)));
            DtData.Columns.Add(new DataColumn("PreviousExperiencedMonth", typeof(string)));
            DtData.Columns.Add(new DataColumn("CurrentExperiencedYear", typeof(string)));
            DtData.Columns.Add(new DataColumn("CurrentExperiencedMonth", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExperiencedYear", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExperiencedMonth", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ModifiedBy", typeof(string)));
            DtData.Columns.Add(new DataColumn("ModifiedDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("OTRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("OT", typeof(string)));
            DtData.Columns.Add(new DataColumn("RevFlag", typeof(string)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("RevDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("IFSCNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BloodGroup", typeof(string)));
            DtData.Columns.Add(new DataColumn("PANCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SaturdayWorkingday", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("StartTime", typeof(string)));
            DtData.Columns.Add(new DataColumn("EndTime", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("UANNO", typeof(string)));
            DtData.Columns.Add(new DataColumn("BranchName", typeof(string)));
            DtData.Columns.Add(new DataColumn("ContractCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("WorkingLocation", typeof(string)));
            DtData.Columns.Add(new DataColumn("LunchApplicable", typeof(string)));
            DtData.Columns.Add(new DataColumn("OTDivisible", typeof(string)));
            DtData.Columns.Add(new DataColumn("OTType", typeof(string)));
            DtData.Columns.Add(new DataColumn("RotationalShift", typeof(string)));
            DtData.Columns.Add(new DataColumn("OutStationEmployee", typeof(string)));
            DtData.Columns.Add(new DataColumn("PFReq", typeof(string)));
            DtData.Columns.Add(new DataColumn("ESIReq", typeof(string)));
            DtData.Columns.Add(new DataColumn("AllDayWorking", typeof(string)));
            DtData.Columns.Add(new DataColumn("Id", typeof(string)));
            DtData.Columns.Add(new DataColumn("BusinessVertical", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReportTo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmpSkill", typeof(string)));
            DtData.Columns.Add(new DataColumn("filepath", typeof(string)));
            DtData.Columns.Add(new DataColumn("Imagepath1", typeof(string)));



            if (txtfileuploadDt.Text == "")
            {

                MessageBox.Show("Please upload valid Excel File");
                GrdGrnSumm1.DataSource = null;
            }


            else
            {
        



                for (int i = 1; i < GrdGrnSumm1.Rows.Count - 1; i++)
                {
                    DRow = DtData.NewRow();

                    DRow["EmployeeCategory"] = Convert.ToString(GrdGrnSumm1[i, 0]);
                    DRow["EmployeeType"] = Convert.ToString(GrdGrnSumm1[i, 1]);
                    DRow["EmployeeCode"] = Convert.ToString(GrdGrnSumm1[i, 2]);
                    DRow["EmployeeName"] = Convert.ToString(GrdGrnSumm1[i, 3]);
                    DRow["IncNo"] = Convert.ToString(GrdGrnSumm1[i, 4]);
                    DRow["DepartmentCode"] = Convert.ToString(GrdGrnSumm1[i, 5]);
                    DRow["DesignationCode"] = Convert.ToString(GrdGrnSumm1[i, 6]);
                    DRow["Gender"] = Convert.ToString(GrdGrnSumm1[i, 7]);
                    DRow["DateOfBirth"] = Convert.ToString(GrdGrnSumm1[i, 8]);
                    DRow["MaritalSatus"] = Convert.ToString(GrdGrnSumm1[i, 9]);
                    DRow["DateOfJoin"] = Convert.ToString(GrdGrnSumm1[i, 10]);
                    DRow["DateOfConfirm"] = Convert.ToString(GrdGrnSumm1[i, 11]);
                    DRow["InterviewDate"] = Convert.ToString(GrdGrnSumm1[i, 12]);
                    DRow["PFNo"] = Convert.ToString(GrdGrnSumm1[i, 13]);
                    DRow["ESINo"] = Convert.ToString(GrdGrnSumm1[i, 14]);
                    DRow["CostCenter"] = Convert.ToString(GrdGrnSumm1[i, 15]);
                    DRow["IDCardNo"] = Convert.ToString(GrdGrnSumm1[i, 16]);
                    DRow["SwapCardNo"] = Convert.ToString(GrdGrnSumm1[i, 17]);
                    DRow["BankName"] = Convert.ToString(GrdGrnSumm1[i, 18]);
                    DRow["SalaryACNo"] = Convert.ToString(GrdGrnSumm1[i, 19]);
                    DRow["IDProfType"] = Convert.ToString(GrdGrnSumm1[i, 20]);
                    DRow["IDProfNo"] = Convert.ToString(GrdGrnSumm1[i, 21]);
                    DRow["WorkingStatus"] = Convert.ToString(GrdGrnSumm1[i, 22]);
                    DRow["NormalWorkingHours"] = Convert.ToString(GrdGrnSumm1[i, 23]);
                    DRow["DateOfResign"] = Convert.ToString(GrdGrnSumm1[i, 24]);
                    DRow["SaturdayHoliday"] = Convert.ToString(GrdGrnSumm1[i, 25]);
                    DRow["FirstInLastOut"] = Convert.ToString(GrdGrnSumm1[i, 26]);
                    DRow["DailyTimeSheet"] = Convert.ToString(GrdGrnSumm1[i, 27]);
                    DRow["Present"] = Convert.ToString(GrdGrnSumm1[i, 28]);
                    DRow["LateCount"] = Convert.ToString(GrdGrnSumm1[i, 29]);
                    DRow["FatherOrHusband"] = Convert.ToString(GrdGrnSumm1[i, 30]);
                    DRow["SpouseName"] = Convert.ToString(GrdGrnSumm1[i, 31]);
                    DRow["TempAddress1"] = Convert.ToString(GrdGrnSumm1[i, 32]);
                    DRow["TempAddress2"] = Convert.ToString(GrdGrnSumm1[i, 33]);
                    DRow["TempCity"] = Convert.ToString(GrdGrnSumm1[i, 34]);
                    DRow["TempPincode"] = Convert.ToString(GrdGrnSumm1[i, 35]);
                    DRow["TempState"] = Convert.ToString(GrdGrnSumm1[i, 36]);
                    DRow["TempCountry"] = Convert.ToString(GrdGrnSumm1[i, 37]);
                    DRow["TempPhoneNo"] = Convert.ToString(GrdGrnSumm1[i, 38]);
                    DRow["PermtAddress1"] = Convert.ToString(GrdGrnSumm1[i, 39]);
                    DRow["PermtAddress2"] = Convert.ToString(GrdGrnSumm1[i, 40]);
                    DRow["PermtCity"] = Convert.ToString(GrdGrnSumm1[i, 41]);
                    DRow["PermtPincode"] = Convert.ToString(GrdGrnSumm1[i, 42]);
                    DRow["PermtState"] = Convert.ToString(GrdGrnSumm1[i, 43]);
                    DRow["PermtCountry"] = Convert.ToString(GrdGrnSumm1[i, 44]);
                    DRow["PermtPhoneNo"] = Convert.ToString(GrdGrnSumm1[i, 45]);
                    DRow["ImagePath"] = Convert.ToString(GrdGrnSumm1[i, 46]);
                    DRow["MobileNo1"] = Convert.ToString(GrdGrnSumm1[i, 47]);
                    DRow["Email1"] = Convert.ToString(GrdGrnSumm1[i, 48]);
                    DRow["MobileNo2"] = Convert.ToString(GrdGrnSumm1[i, 49]);
                    DRow["Email2"] = Convert.ToString(GrdGrnSumm1[i, 50]);
                    DRow["PreviousExperiencedYear"] = Convert.ToString(GrdGrnSumm1[i, 51]);
                    DRow["PreviousExperiencedMonth"] = Convert.ToString(GrdGrnSumm1[i, 52]);
                    DRow["CurrentExperiencedYear"] = Convert.ToString(GrdGrnSumm1[i, 53]);
                    DRow["CurrentExperiencedMonth"] = Convert.ToString(GrdGrnSumm1[i, 54]);
                    DRow["ExperiencedYear"] = Convert.ToString(GrdGrnSumm1[i, 55]);
                    DRow["ExperiencedMonth"] = Convert.ToString(GrdGrnSumm1[i, 56]);
                    DRow["UserId"] = Convert.ToString(GrdGrnSumm1[i, 57]);
                    DRow["EntryDate"] = Convert.ToString(GrdGrnSumm1[i, 58]);
                    DRow["ModifiedBy"] = Convert.ToString(GrdGrnSumm1[i, 59]);
                    DRow["ModifiedDate"] = Convert.ToString(GrdGrnSumm1[i, 60]);
                    DRow["OTRate"] = Convert.ToString(GrdGrnSumm1[i, 61]);
                    DRow["OT"] = Convert.ToString(GrdGrnSumm1[i, 62]);
                    DRow["RevFlag"] = Convert.ToString(GrdGrnSumm1[i, 63]);
                    DRow["RevNo"] = Convert.ToString(GrdGrnSumm1[i, 64]);
                    DRow["RevDate"] = Convert.ToString(GrdGrnSumm1[i, 65]);
                    DRow["IFSCNo"] = Convert.ToString(GrdGrnSumm1[i, 66]);
                    DRow["BloodGroup"] = Convert.ToString(GrdGrnSumm1[i, 67]);
                    DRow["PANCardNo"] = Convert.ToString(GrdGrnSumm1[i, 68]);
                    DRow["LocationCode"] = Convert.ToString(GrdGrnSumm1[i, 69]);
                    DRow["SaturdayWorkingday"] = Convert.ToString(GrdGrnSumm1[i, 70]);
                    DRow["ShiftCode"] = Convert.ToString(GrdGrnSumm1[i, 71]);
                    DRow["StartTime"] = Convert.ToString(GrdGrnSumm1[i, 72]);
                    DRow["EndTime"] = Convert.ToString(GrdGrnSumm1[i, 73]);
                    DRow["TotalHrs"] = Convert.ToString(GrdGrnSumm1[i, 74]);
                    DRow["UANNO"] = Convert.ToString(GrdGrnSumm1[i, 75]);
                    DRow["BranchName"] = Convert.ToString(GrdGrnSumm1[i, 76]);
                    DRow["ContractCode"] = Convert.ToString(GrdGrnSumm1[i, 77]);
                    DRow["WorkingLocation"] = Convert.ToString(GrdGrnSumm1[i, 78]);
                    DRow["LunchApplicable"] = Convert.ToString(GrdGrnSumm1[i, 79]);
                    DRow["OTDivisible"] = Convert.ToString(GrdGrnSumm1[i, 80]);
                    DRow["OTType"] = Convert.ToString(GrdGrnSumm1[i, 81]);
                    DRow["RotationalShift"] = Convert.ToString(GrdGrnSumm1[i, 82]);
                    DRow["OutStationEmployee"] = Convert.ToString(GrdGrnSumm1[i, 83]);
                    DRow["PFReq"] = Convert.ToString(GrdGrnSumm1[i, 84]);
                    DRow["ESIReq"] = Convert.ToString(GrdGrnSumm1[i, 85]);
                    DRow["AllDayWorking"] = Convert.ToString(GrdGrnSumm1[i, 86]);
                    DRow["Id"] = Convert.ToString(GrdGrnSumm1[i, 87]);
                    DRow["BusinessVertical"] = Convert.ToString(GrdGrnSumm1[i, 88]);
                    DRow["ReportTo"] = Convert.ToString(GrdGrnSumm1[i, 89]);
                    DRow["EmpSkill"] = Convert.ToString(GrdGrnSumm1[i, 90]);
                    DRow["filepath"] = Convert.ToString(GrdGrnSumm1[i, 91]);
                    DRow["Imagepath1"] = Convert.ToString(GrdGrnSumm1[i, 92]);

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;


                }

                DtInsert = BL.SelectItemDetailsupload("", "Insert", "", "", "", "", "", DtAllocate);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show(DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                GrdGrnSumm1.Clear();
                txtfileuploadDt.Clear();

           

            }


    

        }






    }
}
