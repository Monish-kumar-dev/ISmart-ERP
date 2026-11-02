using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using SWOT_MFG;
using C1.Win.C1FlexGrid;
using System.IO;
namespace SWOT_MFG
{
    public partial class RotationalShiftChange : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable dt6 = new DataTable();
        DataTable SelectData=new DataTable();
        int IncNo;
        String UplodeFile = "";
        string ShiftCode = "";
        String StrAction, StrErrorResult;
        DataTable DtData1 = new DataTable();
        DataRow DRowDt = null;

        public RotationalShiftChange()
        {
            InitializeComponent();
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (C1FromDt.Text != "" && C1ToDt.Text != "")
                {   
                    DataTable dt = new DataTable();
                    DataTable dt1 = new DataTable();
                    dt = BL.RotationalShift("", "", C1FromDt.Text, C1ToDt.Text, "", "", "", "select1");
                    int rowcount = dt.Rows.Count;
                    GrdSummary.Rows = 2;
                    GrdSummary.Col = 0;
                    GrdSummary.Cols = rowcount + 4;
                    GrdSummary.WordWrap = true;
                    GrdSummary[1, 0] = "S.No";
                    GrdSummary[1, 1] = "Employee Code";
                    GrdSummary[1, 2] = "Employee Name";
                    GrdSummary[1, 3] = "SwapCard No";
                    if (dt.Rows.Count > 0)
                    {
                        int r = 4;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSummary[1, r] = Convert.ToDateTime(dt.Rows[i]["StartDate"]).ToString("dd/MM/yyyy");
                            GrdSummary[0, r] = "Rotational Shift (Between Dates)";
                            GrdSummary.set_ColWidth(r, 100);
                            r = r + 1;

                        }                        
                    }
                    dt = BL.RotationalShift("", "", C1FromDt.Text, C1ToDt.Text, TxtDeptCode.Text, TxtDeptCode.Text, "", "SelectShiftChange");
                    dt1 = BL.RotationalShift("", "", C1FromDt.Text, C1ToDt.Text, TxtDeptCode.Text, TxtDeptCode.Text, "", "BtnProcessShiftChange");
                    if (dt.Rows.Count > 0)
                    {
                        GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GrdSummary.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                        GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                        GrdSummary.AllowFreezing = AllowFreezingEnum.Both;
                        GrdSummary.FrozenRows = 2;
                        GrdSummary.FrozenCols = 3;
                        GrdSummary.AllowEditing = false;
                        GrdSummary.AllowSorting = AllowSortingEnum.None;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSummary.Rows = GrdSummary.Rows + 1;
                            GrdSummary[GrdSummary.Rows - 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                            GrdSummary[GrdSummary.Rows - 1, 2] = dt.Rows[i]["EmployeeName"];
                            GrdSummary[GrdSummary.Rows - 1, 3] = SW.SWGet_Name("SwapCardNo", "Tbl_Employeemaster", "Employeecode", dt.Rows[i]["EmployeeCode"].ToString());
                            for (int j = 4; j < GrdSummary.Cols; j++)
                            {
                                var Results1 = from row in dt1.AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1])) && (row.Field<string>("ProcessDate") == Convert.ToString(GrdSummary[1, j])))
                                               select row;
                                DataTable Found1 = new DataTable();
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                //  SelectData = BL.RotationalShift(Convert.ToString(GrdSummary[i, 1]), "", "", "", Convert.ToString(GrdSummary[1, j]), "", "", "BtnProcess");
                                if (Found1.Rows.Count > 0)
                                {
                                    GrdSummary[GrdSummary.Rows - 1, j] = Found1.Rows[0]["ShiftName"].ToString();
                                }
                                else
                                {
                                    GrdSummary[GrdSummary.Rows - 1, j] = "";
                                }
                            }
                        }
                        C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                        for (int i = 1; i < GrdSummary.Cols; i++)
                        {
                            cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                            cc1.TextAlign = TextAlignEnum.CenterCenter;
                            GrdSummary.SetCellStyle(0, i, cc1);
                        }
                        SWRowHeaderNocomp(GrdSummary);
                    }

                    GrdSummary.set_MergeRow(0, true);
                    GrdSummary.AutoSizeCols();
                  
                }
                else
                {
                    MessageBox.Show("From and to date should not be empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            LoadReport();
        }

        public void SWRowHeaderNocomp(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 0; y < gv.Rows.Count - 2; y++)
                {
                    gv[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }


        private void RotationalShiftReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SW.SetFunctionalrights("Supplier Spend", "Purchase Index");
                   // StrAction = "Save";
                    //SW.SWFormButtonStatus(this, "Save");
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("HR", "Rotational Shift Change");
                StrAction = "Save";
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RotationalShiftReport_Load(object sender, EventArgs e)
        {
            DtData1.Columns.Add(new DataColumn("ProcessDate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ShiftCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ShortName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SwapCardNo", typeof(string)));
            ChkUpload.Checked = false;
            BtnUpload.Enabled = false;
            dt6 = BL.SelectShiftMaster("", "ShortName");           
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Rotational":
                    SW.SWComSearch("select DepartmentCode,DepartmentName  from Tbl_DepartmentMaster", "Rotational", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Shift":
                    SW.SWComSearch("SELECT distinct ShiftCode,ShiftName, substring(CONVERT (VARCHAR,StartTime, 108),0,6) as StartTime  ,substring(CONVERT (VARCHAR,EndTime, 108),0,6) as EndTime,substring(CONVERT (VARCHAR,TotalWorkingTime, 108),0,6) as TotalWorkingTime from Tbl_Shift", "Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "substring(CONVERT (VARCHAR,StartTime, 108),0,6)", "StartTime", "substring(CONVERT (VARCHAR,EndTime, 108),0,6)", "EndTime", "substring(CONVERT (VARCHAR,TotalWorkingTime, 108),0,6)", "TotalWorkingTime", "", "", "", "", "", 0, "");
                    break;
            }
        }

        int Flag=0;
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Rotational":
                    TxtDeptCode.Text = FrmView.listvar;
                    TxtDeptName.Text = FrmView.ListSubVar;
                    break;
                case "Shift":
                    GrdSummary[GrdSummary.Row, GrdSummary.Col] = FrmView.ListSubVar;
                    Flag = 0;
                    foreach (DataRow dr in DtData1.Rows)
                    {
                        if (Convert.ToString(dr["ProcessDate"]) == Convert.ToString(GrdSummary[1, GrdSummary.Col]) && Convert.ToString(dr["EmployeeCode"]) == Convert.ToString(GrdSummary[GrdSummary.Row, 1]))
                        {
                            DtData1.Rows.Remove(dr);
                            goto Begin;
                        }
                    }
            Begin:
                    DRowDt = DtData1.NewRow();
                    DRowDt["ProcessDate"] = GrdSummary[1, GrdSummary.Col];
                    DRowDt["ShiftCode"] = FrmView.listvar;
                    DRowDt["EmployeeCode"] = GrdSummary[GrdSummary.Row, 1];
                    DRowDt["SwapCardNo"] = GrdSummary[GrdSummary.Row, 3];
                    DtData1.Rows.Add(DRowDt);
                    break;
            }
        }
        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
           Callsearch("Rotational");
           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftChange");
           FrmV.ShowDialog(this);
            
        }

        private void TxtDeptCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtDeptCode_KeyDown(object sender, KeyEventArgs e)
        {
             int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Rotational");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftChange");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            
        }

        private void TxtDeptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Rotational");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftChange");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            
        }

        private void TxtDeptCode_Leave(object sender, EventArgs e)
        {
            
         LblF11.Visible = false;
            
        }


        private void BtnExport_Click(object sender, EventArgs e)
        {
            
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void GrdSummary_Click(object sender, EventArgs e)
        {

        }

        private void C1FromDt_TextChanged(object sender, EventArgs e)
        {
            if (C1FromDt.Text != "")
            {
                if (C1ToDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(C1ToDt.Text), Convert.ToDateTime(C1FromDt.Text), "To Date") == false)
                    {
                        C1ToDt.Value = null;
                    }
                }
            }
        }

        private void C1ToDt_TextChanged(object sender, EventArgs e)
        {
            if (C1FromDt.Text != "")
            {
                if (C1ToDt.Text != "")
                {
                    if (SW.EntryDtChkLess("To Date", Convert.ToDateTime(C1FromDt.Text), Convert.ToDateTime(C1ToDt.Text), "From Date") == false)
                    {
                        C1ToDt.Value = null;
                    }
                }
            }
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void C1FromDt_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.Delete;
            if ((int)e.KeyCode == keyCode)
            {
                C1FromDt.Value = null;
            }
        }

        private void C1ToDt_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.Delete;
            if ((int)e.KeyCode == keyCode)
            {
                C1ToDt.Value = null;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("HR", "Rotational Shift Change");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                C1FromDt.Value = null;
                C1ToDt.Value = null;
                TxtDeptCode.Clear();
                TxtDeptName.Clear();
                GrdSummary.DataSource = null;
                GrdSummary.Rows = 1;
                DtData1.Rows.Clear();
                GrdShiftChange.DataSource = null;
                ChkUpload.Checked = false;
                BtnUpload.Enabled = false;
                Flag = 0;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Do you want to save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                CodeGen();
                int col = GrdSummary.Cols;
                if (Flag == 1)
                {
                    //DtData1.Rows.Clear();
                    //for (int i = 2; i < GrdSummary.Rows - 1; i++)
                    //{
                    //    for (int j = 3; j <= GrdSummary.Cols - 1; j++)
                    //    {
                    //        if (Convert.ToString(GrdSummary[i, j]) != "")
                    //        {
                    //            DRowDt = DtData1.NewRow();
                    //            DRowDt["ProcessDate"] = GrdSummary[1, j];
                    //            DRowDt["ShiftCode"] = GrdSummary[i, j];
                    //            DRowDt["EmployeeCode"] = GrdSummary[i, 1];
                    //            DtData1.Rows.Add(DRowDt);
                    //        }
                    //    }
                    //}

                    if (GrdSummary.Cols > 2)
                    {
                        DataTable DtData = new DataTable();
                        DataSet Ds = new DataSet();
                        Ds.Tables.Add(DtData1.Copy());
                        String strXml = Ds.GetXml();
                        dt = BL.InsertRotationalShiftChange(ShiftCode, strXml, "Insert", Convert.ToString(GrdSummary[1, 3 + 1]), Convert.ToString(GrdSummary[1, GrdSummary.Cols - 1]), IncNo.ToString(), SWOT_MFG.MdlAuto.StrUserName);
                    }
                }
                else
                {
                    DataTable DtData = new DataTable();
                    DataSet Ds = new DataSet();
                    Ds.Tables.Add(DtData1.Copy());
                    String strXml = Ds.GetXml();
                    dt = BL.InsertRotationalShiftChange(ShiftCode, strXml, "Insert", C1FromDt.Text, C1ToDt.Text, IncNo.ToString(), SWOT_MFG.MdlAuto.StrUserName);
                }
                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("HR", "Rotational Shift Change");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DtData1.Rows.Clear();
                    C1FromDt.Value = null;
                    C1ToDt.Value = null;
                    TxtDeptCode.Clear();
                    TxtDeptName.Clear();
                    GrdSummary.DataSource = null;
                    GrdShiftChange.DataSource = null;
                    GrdShiftChange.Col = 0;
                    GrdShiftChange.Rows = 1;
                    GrdSummary.Rows = 2;
                    ChkUpload.Checked = false;
                    BtnUpload.Enabled = false;
                    Flag = 0;
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            }
        }

        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_RotationalShiftHD", "IncNo", "AccYear", "", MdlAuto.StrAccYear, "");
            ShiftCode = Convert.ToString(String.Format("{0:D4}", IncNo)) + "/" + MdlAuto.StrAccYear;
        }

        private void GrdSummary_DoubleClick(object sender, EventArgs e)
        {
            if (Flag == 0)
            {
                if ((GrdSummary.MouseCol > 2) && (GrdSummary.MouseRow > 1))
                {
                    Callsearch("Shift");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftChange");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void GrdSummary_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (Flag == 0)
                {
                    if ((GrdSummary.Col > 2) && (GrdSummary.Row > 1))
                    {
                        Callsearch("Shift");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftChange");
                        FrmV.ShowDialog(this);
                    }
                }
            }
        }

        private void GrdSummary_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((GrdSummary.Col > 2) && (GrdSummary.Row > 1))
            {
                if (Flag == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {

                        Callsearch("Shift");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftChange");
                        FrmV.ShowDialog(this);

                    }
                }
            }
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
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
        private void FillGridFromExcelSheet(string FilePath, string ext, string isHader)
        {
            GrdSummary.Visible = true;
            GrdSummary.DataSource = null;
            //GrdUpload.ReadOnly = true;

            string connectionString = "";
            if (ext == ".xls")
            {   //For Excel 97-03
                connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            else if (ext == ".xlsx")
            {    //For Excel 07 and greater
                connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            connectionString = String.Format(connectionString, FilePath, isHader);
            OleDbConnection conn = new OleDbConnection(connectionString);
            OleDbCommand cmd = new OleDbCommand();
            OleDbDataAdapter dataAdapter = new OleDbDataAdapter();
            DataTable dt = new DataTable();
            cmd.Connection = conn;
            //Fetch 1st Sheet Name
            conn.Open();
            DataTable dtSchema;
            dtSchema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
            string ExcelSheetName = dtSchema.Rows[0]["TABLE_NAME"].ToString();
            conn.Close();
            //Read all data of fetched Sheet to a Data Table
            conn.Open();
            cmd.CommandText = "SELECT * From [" + ExcelSheetName + "]";
            dataAdapter.SelectCommand = cmd;
            dataAdapter.Fill(dt);
            conn.Close();
            //Bind Sheet Data to GridView
            //gvImportdata.Caption = Path.GetFileName(FilePath);
            GrdSummary.FixedCols = 0;
            GrdSummary.DataSource = dt;
            GrdSummary.FixedCols = 1;
            //GrdSummary.Columns[0].ReadOnly = true;          
            //GrdSummary.Columns[1].ReadOnly = true;
            // GrdUpload.DataBind();
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
            if (txtfileuploadDt.Text != "")
            {
                GrdSummary.Cols = 0;
                GrdSummary.Rows=0;
                Flag = 1;
                GrdSummary.LoadExcel(txtfileuploadDt.Text);
                DtData1.Rows.Clear();
                if (GrdSummary.Cols > 2)
              
                {
                    ////for (int i = 3; i < GrdSummary.Rows; i++)
                    //for (int i = 2; i < GrdSummary.Rows; i++)
                    //{
                    //    for (int j = 4; j <= GrdSummary.Cols - 1; j++)
                    //    {
                    //        if (Convert.ToString(GrdSummary[i, j]) != "")
                    //        {
                    //            DRowDt = DtData1.NewRow();
                    //            DRowDt["ProcessDate"] = GrdSummary[1, j];
                    //            DRowDt["ShortName"] = Convert.ToString(GrdSummary[i, j]).ToUpper();
                    //            //var Results2 = from row in dt6.AsEnumerable()
                    //            //               where ((row.Field<string>("ShortName") ==Convert.ToString(GrdSummary[i, j])))
                    //            //               select row;

                    //            var Results2 = from row in dt6.AsEnumerable()
                    //                           where ((row.Field<string>("ShiftName") == Convert.ToString(GrdSummary[i, j])))
                    //                           select row;

                    //             DataTable Found2 = new DataTable();
                    //             if (Results2.Any())
                    //             {
                    //                 Found2 = Results2.CopyToDataTable();
                    //                 DRowDt["ShiftCode"] = Found2.Rows[0]["ShiftCode"].ToString();
                    //             }
                    //             else
                    //             {
                    //                 MessageBox.Show("Excel containing invalid Shift Code. And click Upload after recorrect", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //                 GrdSummary.Rows = 1;
                    //                 txtfileuploadDt.Clear();
                    //                 return;
                    //             }
                    //            DRowDt["EmployeeCode"] = GrdSummary[i, 1];
                    //            DRowDt["SwapCardNo"] = GrdSummary[i, 3];
                    //            DtData1.Rows.Add(DRowDt);
                    //        }
                    //    }
                    //}

                    for (int i = 2; i < GrdSummary.Rows; i++)
                    {
                        for (int j = 4; j <= GrdSummary.Cols - 1; j++)
                        {
                            if (Convert.ToString(GrdSummary[i, j]) != "")
                            {
                                DRowDt = DtData1.NewRow();
                                DRowDt["ProcessDate"] = GrdSummary[1, j];
                                DRowDt["ShortName"] = Convert.ToString(GrdSummary[i, j]).ToUpper();

                                // FIXED: Case-insensitive & trimmed matching
                                var Results2 = from row in dt6.AsEnumerable()
                                               where !string.IsNullOrEmpty(row.Field<string>("ShiftName")) &&
                                                     row.Field<string>("ShiftName").Trim().ToUpper() == Convert.ToString(GrdSummary[i, j]).Trim().ToUpper()
                                               select row;

                                DataTable Found2 = new DataTable();
                                if (Results2.Any())
                                {
                                    Found2 = Results2.CopyToDataTable();
                                    DRowDt["ShiftCode"] = Found2.Rows[0]["ShiftCode"].ToString();
                                }
                                else
                                {
                                    MessageBox.Show("Excel containing invalid Shift Code. And click Upload after recorrect",
                                                    SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    GrdSummary.Rows = 1;
                                    txtfileuploadDt.Clear();
                                    return;
                                }

                                DRowDt["EmployeeCode"] = GrdSummary[i, 1];
                                DRowDt["SwapCardNo"] = GrdSummary[i, 3];
                                DtData1.Rows.Add(DRowDt);
                            }
                        }
                    }


                }


            }
            else
            {
                MessageBox.Show("Please upload Excel File");
                GrdSummary.DataSource = null;
                //GrdUpload.DataBind();
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
            if (result == DialogResult.OK) // Test result.
            {
                string file = openFileDialog1.FileName;

                String filename = DialogResult.ToString();
                var excelApp = new Excel.Application();
                excelApp.Visible = true;
                txtfileuploadDt.Text = file;
                excelApp.Workbooks.Open(txtfileuploadDt.Text);
            }
        }
        public void SaveFile()
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdShiftChange.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        public void LoadReport()
        {
            try
            {
                //if (C1FromDt.Text != "" && C1ToDt.Text != "")
                //{
                    DataTable dt = new DataTable();
                    DataTable dt1 = new DataTable();
                    dt = BL.RotationalShift("", "", C1FromDt.Text, C1ToDt.Text, "", "", "", "select1");
                    int rowcount = dt.Rows.Count;
                    GrdShiftChange.Rows = 2;
                    GrdShiftChange.Rows = 2;
                    GrdShiftChange.Col = 0;
                    GrdShiftChange.Cols = rowcount + 3;
                    GrdShiftChange.WordWrap = true;
                    GrdShiftChange[1, 0] = "S.No";
                    GrdShiftChange[1, 1] = "Employee Code";
                    GrdShiftChange[1, 2] = "Employee Name";
                    GrdShiftChange[1, 3] = "SwapCard No";

                    if (dt.Rows.Count > 0)
                    {
                        int r = 3;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdShiftChange[1, r] = Convert.ToDateTime(dt.Rows[i]["StartDate"]).ToString("dd/MM/yyyy");
                            GrdShiftChange[0, r] = "Rotational Shift (Between Dates)";
                            GrdShiftChange.set_ColWidth(r, 100);
                            r = r + 1;

                        }
                    }
                    dt = BL.RotationalShift("", "", C1FromDt.Text, C1ToDt.Text, TxtDeptCode.Text, TxtDeptCode.Text, "", "SelectShiftChange");
                    //  dt1 = BL.RotationalShift("", "", C1FromDt.Text, C1ToDt.Text, TxtDeptCode.Text, TxtDeptCode.Text, "", "BtnProcessShiftChange");
                    if (dt.Rows.Count > 0)
                    {
                        GrdShiftChange.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GrdShiftChange.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdShiftChange.AllowMerging = AllowMergingEnum.FixedOnly;
                        GrdShiftChange.AllowDragging = AllowDraggingEnum.Both;
                        GrdShiftChange.AllowFreezing = AllowFreezingEnum.Both;
                        GrdShiftChange.FrozenRows = 2;
                        GrdShiftChange.FrozenCols = 2;
                        GrdShiftChange.AllowEditing = false;
                        GrdShiftChange.AllowSorting = AllowSortingEnum.None;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdShiftChange.Rows = GrdShiftChange.Rows + 1;
                            GrdShiftChange[GrdShiftChange.Rows - 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                            GrdShiftChange[GrdShiftChange.Rows - 1, 2] = dt.Rows[i]["EmployeeName"];
                            GrdShiftChange[GrdShiftChange.Rows - 1, 3] = SW.SWGet_Name("SwapCardNo", "Tbl_Employeemaster", "Employeecode", dt.Rows[i]["EmployeeCode"].ToString());
                         
                            for (int j = 4; j < GrdShiftChange.Cols; j++)
                            {
                                var Results1 = from row in dt1.AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(GrdShiftChange[GrdShiftChange.Rows - 1, 1])) && (row.Field<string>("ProcessDate") == Convert.ToString(GrdShiftChange[1, j])))
                                               select row;
                                DataTable Found1 = new DataTable();
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                //  SelectData = BL.RotationalShift(Convert.ToString(GrdSummary[i, 1]), "", "", "", Convert.ToString(GrdSummary[1, j]), "", "", "BtnProcess");
                                if (Found1.Rows.Count > 0)
                                {
                                    GrdShiftChange[GrdShiftChange.Rows - 1, j] = Found1.Rows[0]["ShiftName"].ToString();
                                }
                                else
                                {
                                    GrdShiftChange[GrdShiftChange.Rows - 1, j] = "";
                                }
                            }
                        }
                        C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdShiftChange.Styles.Add("ColumnColor1");
                        for (int i = 1; i < GrdShiftChange.Cols; i++)
                        {
                            cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                            cc1.TextAlign = TextAlignEnum.CenterCenter;
                            GrdShiftChange.SetCellStyle(0, i, cc1);
                        }
                        SWRowHeaderNocomp(GrdShiftChange);
                    }

                    GrdShiftChange.set_MergeRow(0, true);
                    GrdShiftChange.AutoSizeCols();

                //}
                //else
                //{
                //    MessageBox.Show("From and to date should not be empty");
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            SaveFile();
            //LoadReport();            
        }

        private void ChkUpload_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkUpload.Checked == false)
            {
                BtnUpload.Enabled = false;
                BtnSubmit.Enabled = true;
                Flag = 0;
                txtfileuploadDt.Clear();
            }
            else
            {
                BtnUpload.Enabled = true;
                BtnSubmit.Enabled = false;
                Flag = 1;
            }
        }
       
    }
}
