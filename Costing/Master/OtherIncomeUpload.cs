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
using System.IO;

namespace SWOT_MFG
{
    public partial class OtherIncomeUpload : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String ErrorResult, StrAction;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();     
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        String UplodeFile = "";      


        public OtherIncomeUpload()
        {
            InitializeComponent();
        }

        private void BtnDtBrowse_Click(object sender, EventArgs e)
        {
             try
            {
                TxtUyear.Text = DateTime.Now.Year.ToString();
                if (CmbUMon.Text == "")
                {
                    MessageBox.Show("Choose The Month");
                    return;
                }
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
            if (txtfileuploadDt.Text != "")
            {
                string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
                if (Ext == ".xls" || Ext == ".xlsx")
                {

                    String Path = Convert.ToString(txtfileuploadDt.Text);
                    string item = Convert.ToString(CmbUMon.Text + '-' + TxtUyear.Text);
                    FileCopy(Path, item);
                    FillGridFromExcelSheet(Path, Ext, "yes");
                    txtfileuploadDt.Text = Convert.ToString(UplodeFile);
                    MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                }
                else
                {
                    MessageBox.Show("Please upload valid Excel File");
                    GrdUpload.DataSource = null;
                }
            }
            else
            {
                MessageBox.Show("Please upload Excel File");
                GrdUpload.DataSource = null;
                //GrdUpload.DataBind();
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
            GrdUpload.Visible = true;
            GrdUpload.DataSource = null;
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
            GrdUpload.DataSource = dt;

            GrdUpload.Columns[0].ReadOnly = true;
            GrdUpload.Columns[1].ReadOnly = true;
            // GrdUpload.DataBind();
        }
        private void BtnDtdownload_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                String Path3 = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\otherIncome.xlsx";
                string Extension = System.IO.Path.GetExtension(Path3);
                System.IO.File.Copy(Path3, sfd.FileName + Extension);
                MessageBox.Show("File Downloaded Successfully", SW.strCompanyName);

            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            DataTable dtUploadDT = new DataTable();
            DataRow Dr = null;
            dtUploadDT.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("CustomerName", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Prefix", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("InvoiceDate", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("ItemNo", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("ItemDesc", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Class", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Line", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Qty", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Price", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("AmortCost", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("BaseValue", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Pack", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Forward", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("ProductTotal", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Ed", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Cess", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("SHCess", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Cst", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("VatPer", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("VatAmount", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Tcs", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Total", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("PoNo", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Type", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("SubType", typeof(string)));
            for (int i = 0; i < GrdUpload.RowCount - 1; i++)
            {
                Dr = dtUploadDT.NewRow();
                Dr["CustomerCode"] = Convert.ToString(GrdUpload.Rows[i].Cells[0].Value);
                Dr["CustomerName"] = Convert.ToString(GrdUpload.Rows[i].Cells[1].Value);
                Dr["Prefix"] = Convert.ToString(GrdUpload.Rows[i].Cells[2].Value);
                Dr["InvoiceNo"] = Convert.ToString(GrdUpload.Rows[i].Cells[3].Value);
                Dr["InvoiceDate"] = Convert.ToString(GrdUpload.Rows[i].Cells[4].Value);
                Dr["ItemNo"] = Convert.ToString(GrdUpload.Rows[i].Cells[5].Value);
                Dr["ItemDesc"] = Convert.ToString(GrdUpload.Rows[i].Cells[6].Value);
                Dr["Class"] = Convert.ToString(GrdUpload.Rows[i].Cells[7].Value);
                Dr["Line"] = Convert.ToString(GrdUpload.Rows[i].Cells[8].Value);
                Dr["Qty"] = Convert.ToString(GrdUpload.Rows[i].Cells[9].Value);
                Dr["Price"] = Convert.ToString(GrdUpload.Rows[i].Cells[10].Value);
                Dr["AmortCost"] = Convert.ToString(GrdUpload.Rows[i].Cells[11].Value);
                Dr["BaseValue"] = Convert.ToString(GrdUpload.Rows[i].Cells[12].Value);
                Dr["Pack"] = Convert.ToString(GrdUpload.Rows[i].Cells[13].Value);
                Dr["Forward"] = Convert.ToString(GrdUpload.Rows[i].Cells[14].Value);
                Dr["ProductTotal"] = Convert.ToString(GrdUpload.Rows[i].Cells[15].Value);
                Dr["Ed"] = Convert.ToString(GrdUpload.Rows[i].Cells[16].Value);
                Dr["Cess"] = Convert.ToString(GrdUpload.Rows[i].Cells[17].Value);
                Dr["Cst"] = Convert.ToString(GrdUpload.Rows[i].Cells[18].Value);
                Dr["VatPer"] = Convert.ToString(GrdUpload.Rows[i].Cells[19].Value);
                Dr["VatAmount"] = Convert.ToString(GrdUpload.Rows[i].Cells[20].Value);
                Dr["Tcs"] = Convert.ToString(GrdUpload.Rows[i].Cells[21].Value);
                Dr["Total"] = Convert.ToString(GrdUpload.Rows[i].Cells[22].Value);
                Dr["PoNo"] = Convert.ToString(GrdUpload.Rows[i].Cells[23].Value);
                Dr["Type"] = Convert.ToString(GrdUpload.Rows[i].Cells[24].Value);
                Dr["SubType"] = Convert.ToString(GrdUpload.Rows[i].Cells[25].Value);
                dtUploadDT.Rows.Add(Dr);
                DtAllocate = dtUploadDT;
            }

            if (dtUploadDT.Rows.Count > 0)
            {
                DataTable Dtbank = new DataTable();
                Dtbank = BL.UploadOtherIncome("UploadIncomeother", dtUploadDT, "", CmbUMon.Text, TxtUyear.Text);
                ErrorResult = BL.checkErrorinDatatable(Dtbank);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("" + Dtbank.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    StrAction = "Save";
                    CmbUMon.Enabled = true;
                    CmbUMon.SelectedIndex = -1;
                    dtUploadDT.Rows.Clear();
                    GrdUpload.DataSource = null;
                    SW.SWCntrlsClear(this);
                    GrdUpload.Visible = false;
                  


                }
            }
        }

        private void OtherIncomeUpload_Load(object sender, EventArgs e)
        {
            TxtUyear.Text = DateTime.Now.Year.ToString();
            FillGrid();
            SW.SWGridColor(GrdUpload);
        }

        private void TbctrlCus_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void GrdEditOtherIncome_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdEditOtherIncome.CurrentCell.ColumnIndex == 4)
            {
                StrAction = "Delete";
                if (MessageBox.Show("Do you want to Remove the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    String StrDeleteErrorResult;
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.UploadOtherIncome("Delete", DeleteDtData, "", Convert.ToString(GrdEditOtherIncome.CurrentRow.Cells[0].Value), TxtUyear.Text);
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

        private void FillGrid()
        {
            try
            {
                GrdEditOtherIncome.Rows.Clear();
                DataTable Dtbank = new DataTable();
                dt = BL.UploadOtherIncome("Fill", Dtbank, "", "", TxtUyear.Text);
                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEditOtherIncome.Rows.Add();
                    GrdEditOtherIncome.Rows[i].Cells[0].Value = dt.Rows[i]["SLNo"].ToString();
                    GrdEditOtherIncome.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SLDate"]).ToString("dd/MM/yyyy");
                    GrdEditOtherIncome.Rows[i].Cells[2].Value = dt.Rows[i]["Month"].ToString();
                    GrdEditOtherIncome.Rows[i].Cells[3].Value = dt.Rows[i]["year"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditOtherIncome);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdEditOtherIncome.Rows.Clear();
                DataTable Dtbank = new DataTable();
                dt = BL.UploadOtherIncome("Text", Dtbank, "", Txtsearch.Text, TxtUyear.Text);
                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEditOtherIncome.Rows.Add();
                    GrdEditOtherIncome.Rows[i].Cells[0].Value = dt.Rows[i]["SLNo"].ToString();
                    GrdEditOtherIncome.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["SLDate"]).ToString("dd/MM/yyyy");
                    GrdEditOtherIncome.Rows[i].Cells[2].Value = dt.Rows[i]["Month"].ToString();
                    GrdEditOtherIncome.Rows[i].Cells[3].Value = dt.Rows[i]["year"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditOtherIncome);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherIncomeUp");
            FrmV.ShowDialog(this);
        }

        private void Txtsearch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherIncomeUp");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void Txtsearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherIncomeUp");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void Txtsearch_Enter(object sender, EventArgs e)
        {
            lblhelp.Visible = true;
        }

        private void Txtsearch_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            Txtsearch.Clear();
            FillGrid();

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EditGroup":
                        SW.SWComSearch(" Select Distinct SLNo,SLDate,Month,year from Tbl_OtherIncome where 1=1 ", "EditGroup", "SLNo", "SLDate", this, "where", "Sl No", "Sl Date", "Desc", "Month", "Month", "year", "Year", "", " ", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "EditGroup":
                        Txtsearch.Text = FrmView.listvar;
                        break;               

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void OtherIncomeUpload_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }
    }
}
