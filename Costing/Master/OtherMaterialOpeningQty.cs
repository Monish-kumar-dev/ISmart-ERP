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
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class OtherMaterialOpeningQty : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable Dt1 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        String UplodeFile = "";
        public OtherMaterialOpeningQty()
        {
            InitializeComponent();
        }

        private void OtherMaterialOpeningQty_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOthrqty);
            SW.SWRowHeaderNo(GrdEditqty);
            SW.SWGridColor(GrdOthrqty);
            SW.SWGridColor(GrdEditqty);
            SW.SetFunctionalrights("Costing", "Other Material Opening Qty");
            StrAction = "Save";
            BtnSubmit.Text = "&Submit";
            //SW.SWFormButtonStatus(this, "Save");
            CodeGen();
            TxtYear.Text = DateTime.Now.Year.ToString();
        }

        private void Btncancel_Click(object sender, EventArgs e)
        {
            try
            {
                //SW.SetFunctionalrights("HR", "Raw Material Standard");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdOthrqty.Rows.Clear();
                    SW.SetFunctionalrights("Costing", "Other Material Opening Qty");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    CmbMonth.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblctrlOther_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblctrlOther.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdCaliEnt.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                    }
                }
                //TxtUyear.Text = DateTime.Now.Year.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            try
            {
                GrdEditqty.Rows.Clear();
                DataTable Dtbank = new DataTable();
                dt = BL.OtherMaterialOpeningQty("Fill", new DataTable(), TxtSLNo.Text, SlDate.Text, TxtCategoryCode.Text, "", "", "", 1, 1);
                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEditqty.Rows.Add();
                    GrdEditqty.Rows[i].Cells[0].Value = dt.Rows[i]["SNo"].ToString();
                    GrdEditqty.Rows[i].Cells[1].Value = dt.Rows[i]["Date"].ToString();
                    GrdEditqty.Rows[i].Cells[2].Value = dt.Rows[i]["CategoryCode"].ToString();
                    GrdEditqty.Rows[i].Cells[3].Value = dt.Rows[i]["CategoryName"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditqty);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                DataTable Dtank = new DataTable();
                Dtank = BL.OtherMaterialOpeningQty("No", new DataTable(), TxtSLNo.Text, SlDate.Text, TxtCategoryCode.Text, "", "", "", 1, 1);
                if (Dtank.Rows.Count > 0)
                {
                    if (Dtank.Rows[0][0].ToString() != "")
                    {
                        int RevNo = Convert.ToInt32(Dtank.Rows[0][0].ToString()) + 1;
                        TxtSLNo.Text = RevNo.ToString();

                    }
                    else
                    {
                        TxtSLNo.Text = "1";
                    }
                }
                else
                {
                    TxtSLNo.Text = "1";
                }
                TxtYear.Text = DateTime.Now.Year.ToString();
                SlDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtUyear.Text = DateTime.Now.Year.ToString();
            }
        }

        private void GrdOthrqty_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOthrqty);
        }

        private void GrdOthrqty_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOthrqty);
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.SWGridValidate(GrdOthrqty))
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            //CodeGen();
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertWorkCenter(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertWorkCenter(StrFlagtype);
            }
        }

        private void InsertWorkCenter(String Type)
        {


            DataTable AllocateTbl = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpeningQty", typeof(string)));

            for (int i = 0; i < GrdOthrqty.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();

                DRow["PartNo"] = Convert.ToString(GrdOthrqty.Rows[i].Cells[0].Value);
                DRow["OpeningQty"] = Convert.ToString(GrdOthrqty.Rows[i].Cells[2].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                DtInsert = BL.OtherMaterialOpeningQty("I", DtAllocate, TxtSLNo.Text, SlDate.Text, TxtCategoryCode.Text, TxtYear.Text, CmbMonth.Text, "", 1, 1);

            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.OtherMaterialOpeningQty("U", DtAllocate, TxtSLNo.Text, SlDate.Text, TxtCategoryCode.Text, TxtYear.Text, CmbMonth.Text, "", 1, 1);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                StrAction = "Save";
                CmbMonth.Enabled = true;
                SW.SetFunctionalrights("Costing", "Other Material Opening Qty");
                SW.SWFormButtonStatus(this, "Save");
                CmbMonth.SelectedIndex = -1;
                GrdOthrqty.Rows.Clear();
                SW.SWCntrlsClear(this);
                CodeGen();
                DtData.Rows.Clear();
                FillGrid();
                
                BtnSubmit.Enabled = true;
                CmbMonth.Enabled = true;

            }
        }

        private void Txtsearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdEditqty.Rows.Clear();
                DataTable Dtbank = new DataTable();
                dt = BL.OtherMaterialOpeningQty("SE", new DataTable(), Txtsearch.Text, SlDate.Text, TxtCategoryCode.Text, "", "", "", 1, 1);
                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEditqty.Rows.Add();
                    GrdEditqty.Rows[i].Cells[0].Value = dt.Rows[i]["SNo"].ToString();
                    GrdEditqty.Rows[i].Cells[1].Value = dt.Rows[i]["Date"].ToString();
                    GrdEditqty.Rows[i].Cells[2].Value = dt.Rows[i]["CategoryCode"].ToString();
                    GrdEditqty.Rows[i].Cells[3].Value = dt.Rows[i]["CategoryName"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditqty);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EditGroup":
                        SW.SWComSearch("Select Distinct SNo,Date from  Tbl_MaterialOpeningQtyHT   where 1=1 ", "EditGroup", "SNo", "Date", this, "where", "Sl No", "Sl Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Product":
                        SW.SWComSearch("Select Distinct Matcode,Matname from  Tbl_MaterialHt where Categorycode<>'RM'", "Product", "Matcode", "Matname", this, "where", "Material Code", "Material Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Category":
                        SW.SWComSearch("Select Distinct CategoryCode,CategoryName from Tbl_MaterialCategory where Categorycode<>'RM'", "Category", "CategoryCode", "CategoryName", this, "where", "Category Code", "Category Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditGroupRpt":
                        SW.SWComSearch("Select Distinct SNo,Date from  Tbl_MaterialOpeningQtyHT   where 1=1 ", "EditGroupRpt", "SNo", "Date", this, "where", "Sl No", "Sl Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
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

                    case "Product":

                        int RowCount = GrdOthrqty.RowCount;
                        if ((GrdOthrqty.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdOthrqty, FrmView.listvar, 0))
                            {
                                RowCount = GrdOthrqty.RowCount;
                                GrdOthrqty.Rows.Add();
                                GrdOthrqty.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdOthrqty.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;

                            }
                            else
                            {
                                MessageBox.Show("This  Product Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdOthrqty, FrmView.listvar, 0))
                            {
                                GrdOthrqty.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdOthrqty.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;

                            }
                            else
                            {
                                MessageBox.Show("This  Product Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Category":
                        TxtCategoryCode.Text = FrmView.listvar;
                        TxtCategoryName.Text = FrmView.ListSubVar;
                        break;

                    case "EditGroupRpt":
                        txtGrpCodeSrch.Text = FrmView.listvar;
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void GrdEditqty_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditqty.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdEditqty.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdEditqty.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmCaliEntry_Activated("", e);
                        SW.SetFunctionalrights("Costing", "Other Material Opening Qty");
                        StrAction = "Update";
                        TxtSLNo.Text = Convert.ToString(GrdEditqty.CurrentRow.Cells[0].Value);
                        BtnSubmit.Text = "&Update";
                        CmbMonth.Enabled = false;
                        DisplayHdTable(Convert.ToString(GrdEditqty.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdEditqty.CurrentRow.Cells[0].Value), "SelectDt");
                        TblctrlOther.SelectedTab = Add;


                    }
                    else if (GrdEditqty.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Costing", "Other Material Opening Qty");
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();


                            DeleteDtData = BL.OtherMaterialOpeningQty("D", new DataTable(), Convert.ToString(GrdEditqty.CurrentRow.Cells[0].Value), SlDate.Text, TxtCategoryCode.Text, "", "", "", 1, 1);
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                FillGrid();
                                CodeGen();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            BtnSubmit.Enabled = true;

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String group, String FlagType)
        {
            try
            {
                GrdOthrqty.Rows.Clear();
                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();
                ds = BL.OtherMaterialOpeningQty("S1", Selectdt, group, "", "", "", "", "", 1, 1);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdOthrqty.Rows.Add();
                        GrdOthrqty.Rows[i].Cells[0].Value = ds.Rows[i]["PartNo"].ToString();
                        GrdOthrqty.Rows[i].Cells[1].Value = ds.Rows[i]["PartName"].ToString();
                        GrdOthrqty.Rows[i].Cells[2].Value = ds.Rows[i]["OpeningQty"].ToString();


                    }
                    SW.SWRowHeaderNo(GrdOthrqty);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void DisplayHdTable(String group, String FlagType)
        {
            DataTable ds1 = new DataTable();
            DataTable Selectdt1 = new DataTable();
            ds1 = BL.OtherMaterialOpeningQty("SE", Selectdt1, group, "", "", "", "", "", 1, 1);
            int row = ds1.Rows.Count;
            if (row > 0)
            {
                TxtYear.Text = ds1.Rows[0]["Year"].ToString();
                SlDate.Text = ds1.Rows[0]["Date"].ToString();
                TxtSLNo.Text = ds1.Rows[0]["SNo"].ToString();
                CmbMonth.Text = ds1.Rows[0]["Month"].ToString();
                TxtCategoryCode.Text = ds1.Rows[0]["CategoryCode"].ToString();
                TxtCategoryName.Text = ds1.Rows[0]["CategoryName"].ToString();
            }
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            Txtsearch.Clear();
            FillGrid();
        }

        private void GrdOthrqty_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdOthrqty.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Product");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                FrmV.ShowDialog(this);
            }
        }

        private void GrdOthrqty_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdOthrqty.CurrentCell.ColumnIndex == 0)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                    FrmV.ShowDialog(this);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdOthrqty);
                    SW.SWRowHeaderNo(GrdOthrqty);
                }
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void GrdOthrqty_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdOthrqty.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
        }

        private void TxtCategoryCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Category");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
            FrmV.ShowDialog(this);
        }

        private void TxtCategoryCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Category");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtCategoryCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Category");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
            FrmV.ShowDialog(this);
        }

        private void Txtsearch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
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

        private void BtnSave_Click(object sender, EventArgs e)
        {

            DataTable DtUpAllocate = new DataTable();
            DataTable DtUpInsert = new DataTable();
            DataTable DtUpData = new DataTable();
            DataRow DRow = null;

            DtUpData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtUpData.Columns.Add(new DataColumn("Category", typeof(string)));
            DtUpData.Columns.Add(new DataColumn("OpeningQty", typeof(string)));

            for (int i = 0; i < GrdUpload.RowCount - 1; i++)
            {
                DRow = DtUpData.NewRow();
                DRow["ItemCode"] = Convert.ToString(GrdUpload.Rows[i].Cells[4].Value);
                DRow["Category"] = Convert.ToString(GrdUpload.Rows[i].Cells[1].Value);
                DRow["OpeningQty"] = Convert.ToString(GrdUpload.Rows[i].Cells[17].Value);
                DtUpData.Rows.Add(DRow);
                DtUpAllocate = DtUpData;
            }
            if (DtUpAllocate.Rows.Count > 0)
            {
                DataTable Dtbank = new DataTable();
                Dtbank = BL.UploadOpeningMaterial1("UploadHT", DtUpAllocate, "", TxtUyear.Text, CmbUMon.Text);
                ErrorResult = BL.checkErrorinDatatable(Dtbank);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("" + Dtbank.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    StrAction = "Save";
                    CmbUMon.Enabled = true;
                    CmbUMon.SelectedIndex = -1;
                    DtUpAllocate.Rows.Clear();
                    GrdUpload.DataSource = null;
                    SW.SWCntrlsClear(this);
                    GrdUpload.Visible = false;
                    FillGrid();
                    CodeGen();
                    BtnSubmit.Enabled = true;


                }
            }
        }

        private void BtnDownload_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                String Path3 = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\OtherMaterial.xlsx";
                string Extension = System.IO.Path.GetExtension(Path3);
                System.IO.File.Copy(Path3, sfd.FileName + Extension);
                MessageBox.Show("File Downloaded Successfully", SW.strCompanyName);

            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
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
            // GrdUpload.DataBind();
        }

        private void GrdUpload_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdUpload);
        }

        private void GrdUpload_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdUpload);
        }

        private void txtGrpCodeSrch_Enter(object sender, EventArgs e)
        {
            Help.Visible = true;
        }

        private void txtGrpCodeSrch_Leave(object sender, EventArgs e)
        {
            Help.Visible = false;
        }

        private void txtGrpCodeSrch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroupRpt");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
            FrmV.ShowDialog(this);
        }

        private void txtGrpCodeSrch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroupRpt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtGrpCodeSrch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroupRpt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OtherOpen");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRCustomer.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.OtherMaterialOpeningQty("OtherMatOpenRpt", dtL1, txtGrpCodeSrch.Text, SlDate.Text, TxtCategoryCode.Text, TxtYear.Text, CmbMonth.Text, "", 1, 1);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRCustomer.Rows.Add();
                    GrdRCustomer[i, 1] = dt.Rows[i - 1]["SNo"].ToString();
                    GrdRCustomer[i, 2] = dt.Rows[i - 1]["Date"].ToString();
                    GrdRCustomer[i, 3] = dt.Rows[i - 1]["CategoryCode"].ToString();
                    GrdRCustomer[i, 4] = dt.Rows[i - 1]["CategoryName"].ToString();
                    GrdRCustomer[i, 5] = dt.Rows[i - 1]["Month"].ToString();
                    GrdRCustomer[i, 6] = dt.Rows[i - 1]["Year"].ToString();
                    GrdRCustomer[i, 7] = dt.Rows[i - 1]["PartNo"].ToString();
                    GrdRCustomer[i, 8] = dt.Rows[i - 1]["PartName"].ToString();
                    GrdRCustomer[i, 9] = dt.Rows[i - 1]["OpeningQty"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(GrdRCustomer);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRCustomer.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtGrpCodeSrch.Clear();
            GrdRCustomer.Rows.Count = 1;
        }

        private void Report_Click(object sender, EventArgs e)
        {

        }
    }
}
