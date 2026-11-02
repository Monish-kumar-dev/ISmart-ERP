using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;


namespace SWOT_MFG
{
    public partial class frmPartyExpensesUpload : Form
    {
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        String StrAction, StrErrorResult, ErrorResult;
        SWOTCommon SW = new SWOTCommon();
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        public frmPartyExpensesUpload()
        {
            InitializeComponent();
        }





        private void Grdcustomer_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(gridUpload);
        }

        private void Grdcustomer_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(gridUpload);
        }

        private void BtnDtdownload_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                String Path = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\PartyExpenseFormatforUpload.xlsx";
                string Extension = System.IO.Path.GetExtension(Path);
                System.IO.File.Copy(Path, sfd.FileName + Extension, true);
                MessageBox.Show("File Downloaded Successfully", SW.strCompanyName);

            }
        }

        private void frmPartyExpensesUpload_Load(object sender, EventArgs e)
        {
            SW.SWGridColor(gridUpload);
            DateTime dt = DateTime.Now;
            TxtYear.Text = dt.Year.ToString();

        }

        private void BtnDtBrowse_Click(object sender, EventArgs e)
        {
            try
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

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnDtupload_Click(object sender, EventArgs e)
        {
            try
            {
                if (txtfileuploadDt.Text != "")
                {
                    string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
                    if (Ext == ".xls" || Ext == ".xlsx")
                    {
                        string FilePath = txtfileuploadDt.Text;
                        FileCopy1();
                        FillGridFromExcelSheet(FilePath, Ext, "yes");
                        // progressBar1.Visible = true;
                    }
                    else
                    {
                        MessageBox.Show("Please upload valid Excel File");
                        gridUpload.DataSource = null;

                    }
                }
                else
                {
                    MessageBox.Show("Please Browse the file");
                    return;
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


        private void FileCopy1()
        {
            try
            {

                string sp = txtfileuploadDt.Text;
                string[] sps;
                string UplodeFile = "";
                sps = sp.Split(".".ToCharArray());
                string fileName = CmpMonth.Text + TxtYear.Text;
                string sourcePath = txtfileuploadDt.Text;
                string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\Upload Documents";
                string sourceFile = System.IO.Path.Combine(sourcePath);
                UplodeFile = System.IO.Path.Combine(sourcePath);
                string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                if (!System.IO.Directory.Exists(targetPath))
                {
                    System.IO.Directory.CreateDirectory(targetPath);
                }
                UplodeFile = destFile;
                string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\Upload Documents\\" + fileName + "." + sps.Last();
                string File = System.IO.Path.GetFileName(ExsitFile);

                if (File == fileName + "." + sps.Last())
                {
                    try
                    {
                        System.IO.File.Delete(ExsitFile);
                    }
                    catch (System.IO.IOException iox)
                    {
                        Console.WriteLine(iox.Message);
                    }
                }
                System.IO.File.Copy(sourceFile, destFile, true);
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }


        private void FillGridFromExcelSheet(string FilePath, string ext, string isHader)
        {
            gridUpload.Visible = true;
            SW.SWGridColor(gridUpload);

            gridUpload.DataSource = null;
            //  gridUpload.DataBind();
            string connectionString = "";
            if (ext == ".xls")
            {   //For Excel 97-03
                connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR=Yes;IMEX=1;'";
            }
            else if (ext == ".xlsx")
            {    //For Excel 07 and greater
                connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1};IMEX=1;'";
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
            dt = dt.Select("Item<>''").CopyToDataTable();
            conn.Close();
            //Bind Sheet Data to GridView
            //gvImportdata.Caption = Path.GetFileName(FilePath);
            gridUpload.DataSource = dt;
        }

        private void button5_Click(object sender, EventArgs e)
        {
            if (SW.ValidateForm(this))
            {
                SaveData();
            }
        }

        private void SaveData()
        {


            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("GRNNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SupplierCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SupplierName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Item", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description1", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description2", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AcceptedQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UnitRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalBillAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Account", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Department", typeof(string)));
            DtData.Columns.Add(new DataColumn("CostHead", typeof(string)));

            for (int i = 0; i < gridUpload.RowCount - 1; i++)
            {
               
                    DRow = DtData.NewRow();

                    DRow["GRNNo"] = Convert.ToString(gridUpload.Rows[i].Cells[1].Value);
                    if (Convert.ToString(gridUpload.Rows[i].Cells[2].Value) != "")
                    {
                        DRow["SupplierCode"] = Convert.ToString(gridUpload.Rows[i].Cells[2].Value);
                    }
                    else
                    {
                        DRow["SupplierCode"] = SW.SWGet_Name("PartyCode", "Tbl_VendorHd", "PartyName", Convert.ToString(gridUpload.Rows[i].Cells[3].Value));
                    }
                    DRow["SupplierName"] = Convert.ToString(gridUpload.Rows[i].Cells[3].Value);
                    if (Convert.ToString(gridUpload.Rows[i].Cells[4].Value) != "")
                    {
                        DRow["Item"] = Convert.ToString(gridUpload.Rows[i].Cells[4].Value);
                    }
                    else
                    {
                        DRow["Item"] = SW.SWGet_Name("Matcode", "Tbl_MaterialHt", "Matname", Convert.ToString(gridUpload.Rows[i].Cells[5].Value));
                    }
                    DRow["Description1"] = Convert.ToString(gridUpload.Rows[i].Cells[5].Value);
                    DRow["Description2"] = Convert.ToString(gridUpload.Rows[i].Cells[6].Value);
                    DRow["InvNo"] = Convert.ToString(gridUpload.Rows[i].Cells[7].Value);
                    DRow["InvDate"] = Convert.ToString(gridUpload.Rows[i].Cells[8].Value);
                    DRow["AcceptedQty"] = Convert.ToString(gridUpload.Rows[i].Cells[9].Value);
                    DRow["UnitRate"] = Convert.ToString(gridUpload.Rows[i].Cells[11].Value);
                    DRow["TotalBillAmount"] = Convert.ToString(gridUpload.Rows[i].Cells[12].Value);
                    DRow["Account"] = Convert.ToString(gridUpload.Rows[i].Cells[13].Value);
                    DRow["AccountName"] = Convert.ToString(gridUpload.Rows[i].Cells[14].Value);
                    DRow["Department"] = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", Convert.ToString(gridUpload.Rows[i].Cells[16].Value));
                    DRow["CostHead"] = SW.SWGet_Name("SubGroup_code", "Tbl_SubGroupCosting", "SubGroup_name", Convert.ToString(gridUpload.Rows[i].Cells[15].Value));
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                
            }
            if (DtAllocate.Rows.Count > 0)
            {
                DataTable Dtbank = new DataTable();
                Dtbank = BL.UploadProduct2("UploadPartyExpense", DtAllocate, "", CmpMonth.Text, TxtYear.Text);
                ErrorResult = BL.checkErrorinDatatable(Dtbank);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Uploaded Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    gridUpload.DataSource = null;
                    SW.SWCntrlsClear(this);
                    gridUpload.Visible = false;
                    txtfileuploadDt.Clear();
                    // SW.SWFormButtonStatus(this, "Save");

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }

            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Party":
                    SW.SWComSearch("select distinct Slno,Sldate,schmonth,schyear from Tbl_PartyExpenceHT  where flag is null ", "Party", "Slno", "Sldate", this, "where", "SLNo", "SL Date", "Asc", "schmonth", "Month", "schyear", "Year", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Party":
                    Txtsearch.Text = FrmView.listvar;

                    break;
            }
        }
        private void FillGrid()
        {
            GrdEditParty.Rows.Clear();
            DataTable dtselect = new DataTable();

            dtselect = BL.UploadProduct2("Fill", dtselect, "", "", "");
            if (dtselect.Rows.Count > 0)
            {
                for (int i = 0; i < dtselect.Rows.Count; i++)
                {
                    GrdEditParty.Rows.Add();
                    GrdEditParty.Rows[i].Cells[0].Value = dtselect.Rows[i]["Slno"].ToString();
                    GrdEditParty.Rows[i].Cells[1].Value = Convert.ToDateTime(dtselect.Rows[i]["Sldate"]).ToString("dd/MM/yyyy");
                    GrdEditParty.Rows[i].Cells[2].Value = dtselect.Rows[i]["schmonth"].ToString();
                    GrdEditParty.Rows[i].Cells[3].Value = dtselect.Rows[i]["schyear"].ToString();

                }
                SW.SWRowHeaderNo(GrdEditParty);
            }
        }

        private void GrdEditParty_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdEditParty.CurrentCell.ColumnIndex == 4)
            {
                StrAction = "Delete";
                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    String StrDeleteErrorResult;
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.UploadProduct2("Delete", DeleteDtData, "", Convert.ToString(GrdEditParty.CurrentRow.Cells[0].Value), TxtYear.Text);
                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                    if (StrDeleteErrorResult == "547")
                    {
                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                    }
                    else if (StrDeleteErrorResult == "No Error")
                    {
                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        FillGrid();
                    }
                    else
                    {
                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                    }


                }
            }

        }

        private void Txtsearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (Txtsearch.Text != "")
                {

                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.UploadProduct2("Fill", selectDtData, "", Txtsearch.Text, "");
                    GrdEditParty.Rows.Clear();
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdEditParty.Rows.Add();
                            GrdEditParty.Rows[i].Cells[0].Value = selectDtData.Rows[i]["Slno"].ToString();
                            //GrdEditParty.Rows[i].Cells[1].Value = selectDtData.Rows[i]["Sldate"].ToString();
                            GrdEditParty.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["Sldate"]).ToString("dd/MM/yyyy");
                            GrdEditParty.Rows[i].Cells[2].Value = selectDtData.Rows[i]["schmonth"].ToString();
                            GrdEditParty.Rows[i].Cells[3].Value = selectDtData.Rows[i]["schyear"].ToString();
                        }
                        SW.SWRowHeaderNo(GrdEditParty);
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

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("Party");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartExpense");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Txtsearch, label4, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Party");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartExpense");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Party");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartExpense");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_Leave(object sender, EventArgs e)
        {

            try
            {
                //label8.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            try
            {
                Txtsearch.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbctrlCus_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }




    }
}









