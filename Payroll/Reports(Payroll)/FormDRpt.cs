using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;
//using Microsoft.Office.Interop.Excel;
//using Excel = Microsoft.Office.Interop.Excel;

namespace SWOT_MFG
{
    public partial class FormDRpt : Form
    {
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer(); string ErrorResult;
        public FormDRpt()
        {
            InitializeComponent();
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int WM_QUERYENDSESSION = 0x11;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            else if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            System.Data.DataTable DtEmp = new System.Data.DataTable();
            c1FlexGrid1.Cols.Frozen = 1;
            DtEmp = BL.SelectFormD("", "SelectDesig", "", "");
            if (DtEmp.Rows.Count > 0)
            {
                int MenEmp = 0, Woemp = 0;
                for (int i = 0; i < DtEmp.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    //c1FlexGrid1[i + 1, 1] = DtEmp.Rows[i]["DesignationName"].ToString();
                   // c1FlexGrid1[i + 1, 1] = DtEmp.Rows[i]["DesignationCode"].ToString();
                    c1FlexGrid1[i + 1, 1] = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", DtEmp.Rows[i]["DesignationCode"].ToString());
                    c1FlexGrid1[i + 1, 3] = DtEmp.Rows[i]["Male"].ToString();
                    c1FlexGrid1[i + 1, 4] = DtEmp.Rows[i]["Femele"].ToString();
                    MenEmp = MenEmp + Convert.ToInt32(c1FlexGrid1[i + 1, 3]);
                    Woemp = Woemp + Convert.ToInt32(c1FlexGrid1[i + 1, 4]);
                }
                MenEmployee.Text = MenEmp.ToString();
                WomenEmp.Text = Woemp.ToString();
                TotalEmp.Text = (MenEmp + Woemp).ToString();
            }
            System.Data.DataTable DtCalc = new System.Data.DataTable();
            string Mon = (CmbMonth.SelectedIndex + 1).ToString();
            for (int i = 1; i <= c1FlexGrid1.Rows.Count - 1; i++)
            {
                DtCalc = BL.SelectFormD(Convert.ToString(c1FlexGrid1[i, 1]), "SalryProcess", Mon, TxtYear.Text);
                if (DtCalc.Rows.Count > 0)
                {
                    c1FlexGrid1[i, 5] = DtCalc.Rows[0]["NetAmount"].ToString();
                    c1FlexGrid1[i, 6] = DtCalc.Rows[0]["Basic"].ToString();
                    c1FlexGrid1[i, 7] = DtCalc.Rows[0]["Da"].ToString();
                    c1FlexGrid1[i, 8] = DtCalc.Rows[0]["Hra"].ToString();
                }
            }

            for (int c = 2; c < c1FlexGrid1.Cols.Count - 1; c++)
            {
                c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
            }
            SW.SWRowHeaderNocomp(c1FlexGrid1);
            c1FlexGrid1.AutoSizeCols();
        }

        private void FormDRpt_Load(object sender, EventArgs e)
        {
            c1FlexGrid1.Cols.Count = 11;
            c1FlexGrid1[0, 1] = "Category of workers";
            c1FlexGrid1[0, 2] = "Brief description of work";
            c1FlexGrid1[0, 3] = "No of men employed";
            c1FlexGrid1[0, 4] = "No of women employed";
            c1FlexGrid1[0, 5] = "Rate of remuneration paid";
            c1FlexGrid1[0, 6] = "Basic wage of salary";
            c1FlexGrid1[0, 7] = "Dearness allowance";
            c1FlexGrid1[0, 8] = "House Rent Allowance";
            c1FlexGrid1[0, 9] = "Other Allowance ";
            c1FlexGrid1[0, 10] = "Cash value of concessional supply of essential commodities";
            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtYear.Text = DateTime.Now.Year.ToString();
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            CmbMonth.SelectedIndex = -1;
            SW.SWCntrlsClear(this);
        }
        //public String ExcelToDataTable()
        //{
            //Blayer BL = new Blayer();
            //System.Data.DataSet DtAllocate = new System.Data.DataSet();
            //System.IO.FileInfo VarFile = new System.IO.FileInfo(TxtFileName.Text);
            //string StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\";
            //string StrFileName = "Enumeration" + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".xls";
            //VarFile.CopyTo(StrFolderPath + StrFileName);
            //DtAllocate = BL.GetExcel1(StrFolderPath + StrFileName, "[Sheet1$]");
            //DataSet DsReturn = new DataSet();
            //System.Data.DataTable dTable = new System.Data.DataTable();
            //dTable = DtAllocate.Tables[0];
            //System.Data.DataTable AllocateTbl = new System.Data.DataTable();
            //System.Data.DataTable DtData = new System.Data.DataTable();

            //DataRow DRow = null;

            //DtData.Columns.Add(new DataColumn("Category of workers", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Brief description of work", typeof(String)));
            //DtData.Columns.Add(new DataColumn("No of men employed", typeof(String)));
            //DtData.Columns.Add(new DataColumn("No of women employed", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Rate of remuneration paid", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Basic wage of salary", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Dearness allowance", typeof(String)));
            //DtData.Columns.Add(new DataColumn("House Rent Allowance", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Other Allowance", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Cash value of concessional supply of essential commodities", typeof(String)));

            //for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
            //{
            //    DRow = DtData.NewRow();
            //    DRow["Category of workers"] = "'" + Convert.ToString(c1FlexGrid1[i, 1]);
            //    DRow["Brief description of work"] = Convert.ToString(c1FlexGrid1[i, 2]);
            //    DRow["No of men employed"] = Convert.ToString(c1FlexGrid1[i, 3]);
            //    DRow["No of women employed"] = Convert.ToString(c1FlexGrid1[i, 4]);
            //    DRow["Rate of remuneration paid"] = Convert.ToString(c1FlexGrid1[i, 5]);
            //    DRow["Basic wage of salary"] = Convert.ToString(c1FlexGrid1[i, 6]);
            //    DRow["Dearness allowance"] = Convert.ToString(c1FlexGrid1[i, 7]);
            //    DRow["House Rent Allowance"] = Convert.ToString(c1FlexGrid1[i, 8]);
            //    DRow["Other Allowance"] = Convert.ToString(c1FlexGrid1[i, 9]);
            //    DRow["Cash value of concessional supply of essential commodities"] = Convert.ToString(c1FlexGrid1[i, 10]);
            //    DtData.Rows.Add(DRow);
            //}
            ////DsReturn = BL.Upload(AllocateTbl);
            ////ErrorResult = BL.checkErrorinDatatable(AllocateTbl);
            ////if (ErrorResult == "No Error")
            ////{

            ////}
            ////else
            ////{
            ////    MessageBox.Show("Error Result :" + ErrorResult.ToString());
            ////}
            //return DsReturn.Tables[0].Rows[0][0].ToString();

           
        //}


        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SWTxtLockedFalse(this);
                //OpenFileDialog openFileDialog1 = new OpenFileDialog();
                //openFileDialog1.Title = "Select a File";
                //openFileDialog1.FileName = "";
                //openFileDialog1.Filter = "Excel files|*.xls;*.xlsx";
                //String ChosenFile = "";
                //if (openFileDialog1.ShowDialog() == DialogResult.OK)
                //{
                //    ChosenFile = openFileDialog1.FileName;
                //}
                //if (ChosenFile == String.Empty)
                //{
                //    return;
                //}
                //TxtFileName.Text = ChosenFile.ToString();

                Microsoft.Office.Interop.Excel.Application Xls = new Microsoft.Office.Interop.Excel.Application();
                Microsoft.Office.Interop.Excel.Workbook XlWkBk = default(Microsoft.Office.Interop.Excel.Workbook);

                String a = Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\Form D Equal Remuneration Act.xlsx";
                SaveFileDialog SV1 = new SaveFileDialog();

                XlWkBk = Xls.Workbooks.Add(a);
                Xls.Visible = true;
                System.Data.DataTable AllocateTbl = new System.Data.DataTable();
                System.Data.DataTable DtData = new System.Data.DataTable();
               // Xls.Workbooks.Open(a,"","","","","","","","","","","","","","");
                DataRow DRow = null;

                DtData.Columns.Add(new DataColumn("Category of workers", typeof(String)));
                DtData.Columns.Add(new DataColumn("Brief description of work", typeof(String)));
                DtData.Columns.Add(new DataColumn("No of men employed", typeof(String)));
                DtData.Columns.Add(new DataColumn("No of women employed", typeof(String)));
                DtData.Columns.Add(new DataColumn("Rate of remuneration paid", typeof(String)));
                DtData.Columns.Add(new DataColumn("Basic wage of salary", typeof(String)));
                DtData.Columns.Add(new DataColumn("Dearness allowance", typeof(String)));
                DtData.Columns.Add(new DataColumn("House Rent Allowance", typeof(String)));
                DtData.Columns.Add(new DataColumn("Other Allowance", typeof(String)));
                DtData.Columns.Add(new DataColumn("Cash value of concessional supply of essential commodities", typeof(String)));

                for (int i = 0; i < c1FlexGrid1.Rows.Count; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["Category of workers"] = "'" + Convert.ToString(c1FlexGrid1[i, 1]);
                    DRow["Brief description of work"] = Convert.ToString(c1FlexGrid1[i, 2]);
                    DRow["No of men employed"] = Convert.ToString(c1FlexGrid1[i, 3]);
                    DRow["No of women employed"] = Convert.ToString(c1FlexGrid1[i, 4]);
                    DRow["Rate of remuneration paid"] = Convert.ToString(c1FlexGrid1[i, 5]);
                    DRow["Basic wage of salary"] = Convert.ToString(c1FlexGrid1[i, 6]);
                    DRow["Dearness allowance"] = Convert.ToString(c1FlexGrid1[i, 7]);
                    DRow["House Rent Allowance"] = Convert.ToString(c1FlexGrid1[i, 8]);
                    DRow["Other Allowance"] = Convert.ToString(c1FlexGrid1[i, 9]);
                    DRow["Cash value of concessional supply of essential commodities"] = Convert.ToString(c1FlexGrid1[i, 10]);
                    DtData.Rows.Add(DRow);
                }
                for (int K = 0; K < DtData.Rows.Count; K++)
                {
                    for (int j = 0; j < DtData.Columns.Count; j++)
                    {
                        Xls.Cells[K + 14, j + 1] = DtData.Rows[K][DtData.Columns[j].ColumnName].ToString();
                    }
                }

                Xls.Cells[c1FlexGrid1.Rows.Count, DtData.Columns.Count].Font.Bold=true;

                Xls.Cells[7, 8] = MenEmployee.Text;
                Xls.Cells[9, 8] = WomenEmp.Text;
                Xls.Cells[11, 4] = TotalEmp.Text;
  
                //xlApp.Cells[].WrapText = true;
                object Xlpath;
                Xlpath = Xls.GetSaveAsFilename("Download Template", "Excel (*.xls), *.xls", 1, "Save As", "Button Text");
                if (Xlpath is string)
                {
                    XlWkBk.SaveAs(Xlpath,
                          Microsoft.Office.Interop.Excel.XlFileFormat.xlWorkbookNormal,
                          Type.Missing,
                          Type.Missing,
                          false,
                          false,
                          Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive,
                          false,
                          false,
                          Type.Missing,
                          Type.Missing,
                          Type.Missing);
                }
                XlWkBk.Close(true, Type.Missing, Type.Missing);
                Xls.Quit();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGrid1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGrid1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }
    }
}
//this.Hide();
//Excel.Application xlApp;
//Excel.Workbook xlWorkBook;
//Excel.Worksheet xlWorkSheet;

//object misValue = System.Reflection.Missing.Value;

//xlApp = new Excel.Application();
//xlWorkBook = xlApp.Workbooks.Add(misValue);
//xlWorkSheet = (Excel.Worksheet)xlWorkBook.Worksheets.get_Item(1);

//xlApp.Columns.ColumnWidth = 15;

//System.Data.DataTable dt = new System.Data.DataTable();
//System.Data.DataTable DtData = new System.Data.DataTable();
//System.Data.DataTable DtAllocate = new System.Data.DataTable();
//dt = DtData;

//DataRow DRow = null;
//DtData.Columns.Add(new DataColumn("Category of workers", typeof(String)));
//DtData.Columns.Add(new DataColumn("Brief description of work", typeof(String)));
//DtData.Columns.Add(new DataColumn("No of men employed", typeof(String)));
//DtData.Columns.Add(new DataColumn("No of women employed", typeof(String)));
//DtData.Columns.Add(new DataColumn("Rate of remuneration paid", typeof(String)));
//DtData.Columns.Add(new DataColumn("Basic wage of salary", typeof(String)));
//DtData.Columns.Add(new DataColumn("Dearness allowance", typeof(String)));
//DtData.Columns.Add(new DataColumn("House Rent Allowance", typeof(String)));
//DtData.Columns.Add(new DataColumn("Other Allowance", typeof(String)));
//DtData.Columns.Add(new DataColumn("Cash value of concessional supply of essential commodities", typeof(String)));

//for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
//{                      
//    DRow = DtData.NewRow();
//    DRow["Category of workers"] = "'" + Convert.ToString(c1FlexGrid1[i, 1]);
//    DRow["Brief description of work"] = Convert.ToString(c1FlexGrid1[i, 2]);
//    DRow["No of men employed"] = Convert.ToString(c1FlexGrid1[i, 3]);
//    DRow["No of women employed"] = Convert.ToString(c1FlexGrid1[i, 4]);
//    DRow["Rate of remuneration paid"] = Convert.ToString(c1FlexGrid1[i, 5]);
//    DRow["Basic wage of salary"] = Convert.ToString(c1FlexGrid1[i, 6]);
//    DRow["Dearness allowance"] = Convert.ToString(c1FlexGrid1[i, 7]);
//    DRow["House Rent Allowance"] = Convert.ToString(c1FlexGrid1[i, 8]);
//    DRow["Other Allowance"] = Convert.ToString(c1FlexGrid1[i, 9]);
//    DRow["Cash value of concessional supply of essential commodities"] = Convert.ToString(c1FlexGrid1[i, 10]);
//    DtData.Rows.Add(DRow);
//}
//xlWorkSheet.get_Range("A14", "J14").Font.Bold = true;
//xlWorkSheet.get_Range("A14", "J14").Font.Size = 11;
//xlWorkSheet.get_Range("A14", "J14").HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
//xlWorkSheet.get_Range("A14", "J14").Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.YellowGreen);
//// xlWorkSheet.get_Range("A3", "AE1048576").Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Brown);
//string[] sHeader = new string[] { "Month:", CmbMonth.Text, "Year:", TxtYear.Text, "FORM-D", "(see Rule 6 of the Equal Remuneration Rules,1976)" ,
//    "Register to be maintained by the employer under Rule 6 of the Equal Remuneration Rules,1976)","Name of the establishment with full address :",
//    "Maya Appliances Pvt LTd","3/140, I.T. Highway, Oggiam, Thoriapakkam,","Chennai - 600097."};

////xlApp.Cells[1, 1] = sHeader[0];
////xlApp.Cells[1, 2] = sHeader[1];
////xlApp.Cells[1, 3] = sHeader[2];
////xlApp.Cells[1, 4] = sHeader[3];
//xlApp.Cells[1, 7] = sHeader[4];
//xlApp.Cells[2, 5] = sHeader[5];
//xlApp.Cells[4, 4] = sHeader[6];
//xlApp.Cells[7, 2] = sHeader[7];
//xlApp.Cells[7, 4] = sHeader[8];
//xlApp.Cells[8, 4] = sHeader[9];
//xlApp.Cells[8, 4] = sHeader[10];

//xlApp.Cells[7, 7] = "Total Number of men workers employed :";

//xlApp.Cells[7, 8] = MenEmployee.Text;
//xlApp.Cells[9, 7] = "Total Number of women workers employed :";
//xlApp.Cells[9, 8] = WomenEmp.Text;
//xlApp.Cells[11, 2] = "Total Number of workers employed :";
//xlApp.Cells[11, 4] = TotalEmp.Text;
////xlApp.Cells[].WrapText = true;


//xlApp.Columns.AutoFit();
//// int Count = 0;
////for (int k = 2; k - 1 < dt.Columns.Count + 1; k++)
////{
////    xlApp.Cells[2, k - 1] = dt.Columns[k - 2].ColumnName;
////    Count++;
////}

//for (int i = 0; i < dt.Rows.Count; i++)
//{
//    for (int j = 0; j < dt.Columns.Count; j++)
//    {
//        xlApp.Cells[i + 14, j + 1] = dt.Rows[i][dt.Columns[j].ColumnName].ToString();
//    }
//}

//xlApp.Columns.AutoFit();
////xlWorkBook.SaveAs("Download1.xls", Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
//xlWorkBook.Close(true, misValue, misValue);
//xlApp.Quit();