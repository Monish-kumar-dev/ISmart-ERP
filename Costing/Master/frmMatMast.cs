using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmMatMast : Form
    {
        Blayer SW = new Blayer();
        SWOTCommon SC = new SWOTCommon();
        String StrAction, StrMatCode;

        public frmMatMast()
        {
            InitializeComponent();
            bindDrop();
            FillGrid1();
        }

        //private void button5_Click(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (BtnSave.Text == "Submit")
        //            SaveGrid("");

        //        else if (BtnSave.Text == "Update")
        //            SaveGrid(StrMatCode);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}


        private void BtnSave_Click(object sender, EventArgs e)
        {
            try
            {
                if (SC.ValidateForm(this))
                {
                    if (SC.SWGridValidate(GrdMaterial))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SC.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            if (BtnSave.Text == "&Submit")
                            {
                                SaveGrid("");
                            }
                            else if (BtnSave.Text == "&Update")
                            {
                                SaveGrid(StrMatCode);
                            }
                            BtnSave.Text = "&Submit";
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


        private void bindDrop()
        {
            DataTable dtcategory = new DataTable();
            DataTable dtuom = new DataTable();
            DataTable dtMatShape = new DataTable();
            DataTable dtstand = new DataTable();
            DataTable dtGrade = new DataTable();
            DataTable dtbank = new DataTable();
            DataTable dtbank1 = new DataTable();
            DataTable dtbank2 = new DataTable();
            DataTable dtbank3 = new DataTable();
            DataTable dtbank4 = new DataTable();
            DataTable dtbank5 = new DataTable();

            dtcategory = SW.SearchMaterial("SearchCategory", "");
            dtuom = SW.SearchMaterial("SearchUOM", "");
            //dtMatShape = SW.SearchMaterial("SearchShape", "");
            dtstand = SW.SearchMaterial("SearchSTD", "");

            dataGridViewTextBoxColumn2.ValueMember = "CategoryCode";
            dataGridViewTextBoxColumn2.DisplayMember = "CategoryName";
            dataGridViewTextBoxColumn2.DataSource = dtcategory;

            dataGridViewTextBoxColumn6.ValueMember = "UomCode";
            dataGridViewTextBoxColumn6.DisplayMember = "UomName";
            dataGridViewTextBoxColumn6.DataSource = dtuom;

            //dataGridViewTextBoxColumn7.DisplayMember = "MaterialShape";
            //dataGridViewTextBoxColumn7.DataSource = dtMatShape;

            dataGridViewTextBoxColumn9.ValueMember = "StandardCode";
            dataGridViewTextBoxColumn9.DisplayMember = "StandardName";
            dataGridViewTextBoxColumn9.DataSource = dtstand;

        }

        private void FillGrid1()
        {
            ProductNo.Rows.Clear();
            DataTable InsertDt = new DataTable();
            try
            {
                DataTable Dtbank = new DataTable();
                Dtbank = SW.SearchMaterial("SelectAll", "");
                for (int i = 0; i < Dtbank.Rows.Count; i++)
                {
                    ProductNo.Rows.Add();
                    ProductNo.Rows[i].Cells[0].Value = Dtbank.Rows[i]["MatCode"].ToString();
                    ProductNo.Rows[i].Cells[1].Value = Dtbank.Rows[i]["Matname"].ToString();
                    ProductNo.Rows[i].Cells[2].Value = Dtbank.Rows[i]["mrpitemcode"].ToString();
                    ProductNo.Rows[i].Cells[3].Value = Dtbank.Rows[i]["CategoryCode"].ToString();
                    ProductNo.Rows[i].Cells[4].Value = Dtbank.Rows[i]["CatName"].ToString();
                    ProductNo.Rows[i].Cells[5].Value = Dtbank.Rows[i]["Uom"].ToString();
                    ProductNo.Rows[i].Cells[6].Value = Dtbank.Rows[i]["Matspec"].ToString();
                    ProductNo.Rows[i].Cells[7].Value = Dtbank.Rows[i]["PurRate"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ProductNo_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(ProductNo.CurrentRow.Cells[0].Value) != "" || Convert.ToString(ProductNo.CurrentRow.Cells[0].Value) != null)
                {
                    DataTable Dt = new DataTable();
                    Dt = null;              
                    string ErrorResult = "";
                    StrMatCode = ProductNo.CurrentRow.Cells[0].Value.ToString();
                    if (ProductNo.CurrentCell.ColumnIndex == 8)
                    {
                        SC.SetFunctionalrights("Costing", "Material Master");  
                        StrAction = "Update";
                        BtnSave.Text = "&Update";
                        DataTable dtgrid = new DataTable();
                        dtgrid = SW.SearchMaterial("Select", Convert.ToString(ProductNo.CurrentRow.Cells[0].Value));
                        fillEditGrid(dtgrid);
                        TblCtrlPrdFamilyMaster.SelectedTab = Add;
                        SC.SWFormButtonStatus(this, "Update");
                    }
                    else if (ProductNo.CurrentCell.ColumnIndex == 9)
                    {
                        SC.SetFunctionalrights("Costing", "Material Master");  
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }                       
                        if (SC.ChkReverseData("This Item Code", "Tbl_BOMNewDt", "MaterialCode", Convert.ToString(ProductNo.CurrentRow.Cells[0].Value), "", "", "Bill Of Material"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SC.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                Dt = SW.InsertMaterial("D", "", "", Convert.ToString(ProductNo.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", Dt, 1, 1);
                                ErrorResult = SW.checkErrorinDatatable(Dt);
                                if (ErrorResult == "No Error")
                                {
                                    FillGrid1();
                                    MessageBox.Show("Deleted Successfully", SC.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }
                                else if (ErrorResult == "No Records")
                                {
                                    FillGrid1();
                                    MessageBox.Show("Deleted Successfully", SC.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }
                            }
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

        private void fillEditGrid(DataTable dtgrid)
        {
            GrdMaterial.Rows.Clear();
            for (int i = 0; i < dtgrid.Rows.Count; i++)
            {
                GrdMaterial.Rows.Add();
                GrdMaterial.Rows[i].Cells[0].Value = dtgrid.Rows[i]["Categorycode"].ToString();
                GrdMaterial.Rows[i].Cells[1].Value = dtgrid.Rows[i]["Matcode"].ToString();
                GrdMaterial.Rows[i].Cells[2].Value = dtgrid.Rows[i]["Matname"].ToString();
                GrdMaterial.Rows[i].Cells[3].Value = dtgrid.Rows[i]["mrpitemcode"].ToString();
                GrdMaterial.Rows[i].Cells[4].Value = dtgrid.Rows[i]["Uom"].ToString();
                GrdMaterial.Rows[i].Cells[5].Value = dtgrid.Rows[i]["Mattype"].ToString();
                GrdMaterial.Rows[i].Cells[6].Value = dtgrid.Rows[i]["Matspec"].ToString();
                GrdMaterial.Rows[i].Cells[7].Value = dtgrid.Rows[i]["Stand"].ToString();

                DataTable Dt = new DataTable();
                Dt = SW.SearchMaterial("SearchGrade", dtgrid.Rows[i]["Stand"].ToString());
                DataGridViewComboBoxCell cbCell = (DataGridViewComboBoxCell)GrdMaterial.CurrentRow.Cells[8];
                cbCell.DataSource = null;
                cbCell.DataSource = Dt;
                cbCell.ValueMember = "GradeCode";
                cbCell.DisplayMember = "GradeName";

                GrdMaterial.Rows[i].Cells[8].Value = dtgrid.Rows[i]["Grad"].ToString();
                GrdMaterial.Rows[i].Cells[9].Value = dtgrid.Rows[i]["offcutwaste"].ToString();
                GrdMaterial.Rows[i].Cells[10].Value = dtgrid.Rows[i]["Length"].ToString();
                GrdMaterial.Rows[i].Cells[11].Value = dtgrid.Rows[i]["Width"].ToString();
                GrdMaterial.Rows[i].Cells[12].Value = dtgrid.Rows[i]["Thickness"].ToString();
                GrdMaterial.Rows[i].Cells[13].Value = dtgrid.Rows[i]["NCPB"].ToString();
                GrdMaterial.Rows[i].Cells[14].Value = dtgrid.Rows[i]["SectionWeight"].ToString();
                GrdMaterial.Rows[i].Cells[15].Value = dtgrid.Rows[i]["componentfinishwgt"].ToString();
                GrdMaterial.Rows[i].Cells[16].Value = dtgrid.Rows[i]["RMType"].ToString();
                GrdMaterial.Rows[i].Cells[17].Value = dtgrid.Rows[i]["PurRate"].ToString();
            }
            //BtnSave.Text = "&Update";
        }

        private void SaveGrid(string MatCode)
        {
            DataTable DtInsert = new DataTable();
            DataTable AllocateTbl = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable dtSaveA = new DataTable();
            DataRow dr = null;
            string ErrorResult = "";

            dtSaveA.Columns.Add(new DataColumn("Categorycode", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("CategoryName", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Matcode", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Matname", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("mrpitemcode", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Uom", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Mattype", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Matspec", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Stand", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Grad", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("offcut", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Length", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Width", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("Thickness", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("NCPB", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("SectionWeight", typeof(decimal)));
            dtSaveA.Columns.Add(new DataColumn("componfiniwgt", typeof(decimal)));
            dtSaveA.Columns.Add(new DataColumn("RMType", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("PurRate", typeof(decimal)));

            for (int i = 0; i < GrdMaterial.Rows.Count; i++)
            {
                int SNo = i + 1;
                dr = dtSaveA.NewRow();
                if (GrdMaterial.Rows[i].Cells[1].Value != null)
                {
                    dtSaveA.Rows.Add(dr);
                    dr["Categorycode"] = Convert.ToString(GrdMaterial.Rows[i].Cells[0].Value);
                    string strcategoryname =SC.SWGet_Name("CategoryName","Tbl_MaterialCategoryNew","CategoryCode",Convert.ToString(GrdMaterial.Rows[i].Cells[0].Value));
                    dr["CategoryName"] = strcategoryname;
                    dr["Matcode"] = Convert.ToString(GrdMaterial.Rows[i].Cells[1].Value);
                    dr["Matname"] = Convert.ToString(GrdMaterial.Rows[i].Cells[2].Value);
                    dr["mrpitemcode"] = Convert.ToString(GrdMaterial.Rows[i].Cells[3].Value);
                    dr["Uom"] = Convert.ToString(GrdMaterial.Rows[i].Cells[4].Value);
                    dr["Mattype"] = Convert.ToString(GrdMaterial.Rows[i].Cells[5].Value);
                    dr["Matspec"] = Convert.ToString(GrdMaterial.Rows[i].Cells[6].Value);
                    dr["Stand"] = Convert.ToString(GrdMaterial.Rows[i].Cells[7].Value);
                    dr["Grad"] = Convert.ToString(GrdMaterial.Rows[i].Cells[8].Value);
                    dr["offcut"] = Convert.ToString(GrdMaterial.Rows[i].Cells[9].Value);
                    dr["Length"] = Convert.ToString(GrdMaterial.Rows[i].Cells[10].Value);
                    dr["Width"] = Convert.ToString(GrdMaterial.Rows[i].Cells[11].Value);
                    dr["Thickness"] = Convert.ToString(GrdMaterial.Rows[i].Cells[12].Value);
                    dr["NCPB"] = Convert.ToString(GrdMaterial.Rows[i].Cells[13].Value);
                    dr["SectionWeight"] = Convert.ToString(GrdMaterial.Rows[i].Cells[14].Value);
                    dr["componfiniwgt"] = Convert.ToString(GrdMaterial.Rows[i].Cells[15].Value);
                    dr["RMType"] = GrdMaterial.Rows[i].Cells[16].Value.ToString();
                    dr["PurRate"] = Convert.ToString(GrdMaterial.Rows[i].Cells[17].Value);
                }
                AllocateTbl = dtSaveA;
            }
            if (BtnSave.Text == "&Submit")
                DtInsert = SW.InsertMaterial("I", "", "", MatCode, "", "", "", "", "", "", "", AllocateTbl, 1, 1);
            else if (BtnSave.Text == "&Update")
                DtInsert = SW.InsertMaterial("U", "", "", MatCode, "", "", "", "", "", "", "", AllocateTbl, 1, 1);
            //int Count = SW.CheckDuplicate("Tbl_MaterialHt", "Matcode", GrdMaterial.Rows[0].Cells[3].Value.ToString());
            //if (Count <= 0)
            //{
            ErrorResult = SW.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                FillGrid1();

                SC.SWCntrlsClear(this);
                GrdMaterial.DataSource = null;
                GrdMaterial.Rows.Clear();
                SC.SetFunctionalrights("Costing", "Material Master");
                StrAction = "Save";
                BtnSave.Text = "&Submit";
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SC.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SC.SWFormButtonStatus(this, "Save");
            }
            else if (ErrorResult == "No Records")
            {
                FillGrid1();
                MessageBox.Show("No Records to Save");
                GrdMaterial.DataSource = null;
                GrdMaterial.Rows.Clear();
                BtnSave.Text = "&Submit";
            }
            else
            {
                //StackTrace st = new StackTrace(true);
                //StackFrame sf = st.GetFrame(0);
                //SW.ErrorReport(SW.GetCurrentPageName(), sf.GetMethod().Name, SW.EncodeJsString(ErrorResult.ToString().Replace("'", "''")), "");
            }
            //}
            //else
            //{
            //    FillGrid1();
            //    MessageBox.Show("Updated Successfully", SC.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //    BtnSave.Text = "&Submit";
            //    SC.SWCntrlsClear(this);
            //    GrdMaterial.DataSource = null;
            //    GrdMaterial.Rows.Clear();
            //}
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //DataTable DtValue = new DataTable();
            //DtValue = SC.GetSearchTable("", "", 1, 100, Txtsearch.Text, "MaterialMaster");
            //ProductNo.Rows.Clear();
            //int count = ProductNo.Rows.Count;
            //for (int i = 0; i < DtValue.Rows.Count; i++)
            //{
            //    ProductNo.Rows.Add();
            //    ProductNo.Rows[i].Cells[0].Value = DtValue.Rows[i]["MatCode"].ToString();
            //    ProductNo.Rows[i].Cells[1].Value = DtValue.Rows[i]["Matname"].ToString();
            //    ProductNo.Rows[i].Cells[2].Value = DtValue.Rows[i]["mrpitemcode"].ToString();
            //    ProductNo.Rows[i].Cells[3].Value = DtValue.Rows[i]["CategoryCode"].ToString();
            //    ProductNo.Rows[i].Cells[4].Value = DtValue.Rows[i]["CategoryName"].ToString();
            //    ProductNo.Rows[i].Cells[5].Value = DtValue.Rows[i]["Uom"].ToString();
            //    ProductNo.Rows[i].Cells[6].Value = DtValue.Rows[i]["Matspec"].ToString();
            //    ProductNo.Rows[i].Cells[7].Value = DtValue.Rows[i]["PurRate"].ToString();
            //}
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                Txtsearch.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmMatMast_Load(object sender, EventArgs e)
        {
            try
            {
                SC.SetFunctionalrights("Costing", "Material Master");
                StrAction = "Save";
                SC.SWFormButtonStatus(this, "Save");
                SC.SWGridColor(GrdMaterial);
                SC.SWGridColor(ProductNo);
                SC.SWRowHeaderNo(GrdMaterial);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ProductNo_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SC.SWRowHeaderNo(ProductNo);
        }

        private void ProductNo_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SC.SWRowHeaderNo(ProductNo);
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                SC.SetFunctionalrights("Costing", "Material Master");
                StrAction = "Cancel";
                if (SC.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SC.SWFormButtonStatus(this, StrAction);
                    GrdMaterial.Rows.Clear();
                    SC.SWCntrlsClear(this);
                    BtnSave.Enabled = true;
                    BtnSave.Text = "&Submit";
                    StrAction = "Save";
                    SC.SWFormButtonStatus(this, StrAction);
                    //FillGrid1();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlPrdFamilyMaster_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (TblCtrlPrdFamilyMaster.SelectedTab.Text == "Edit")
                {

                    SC.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid1();
                    StrAction = "Cancel";
                    //  SW.SWFormButtonStatus(this, "Cancel");

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdMaterial.Rows.Clear();
                        SC.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSave.Text = "&Submit";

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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Mat":
                    SC.SWComSearch("select distinct MatCode,Matname,MRPItemCode from Tbl_MaterialHt", "Mat", "MatCode", "Matname", this, "", "MatCode", "Matname", "Asc", "MRPItemCode", "MF ItemCode", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "RMat":
                    SC.SWComSearch("select distinct MatCode,Matname,MRPItemCode from Tbl_MaterialHt", "RMat", "MatCode", "Matname", this, "", "MatCode", "Matname", "Asc", "MRPItemCode", "MF ItemCode", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Mats":
                    if (!string.IsNullOrEmpty(GrdMaterial.CurrentRow.Cells[0].Value.ToString()))
                    {
                        if (GrdMaterial.CurrentRow.Cells[0].Value.ToString() == "RM")
                        {
                            SC.SWComSearch("select ItemCode,ItemName,CustomerPartNo  from Tbl_Itemhd where (MainGroup='RM' or category='Raw Material') and ItemCode not in (Select Distinct Matcode from Tbl_MaterialHt)", "Mats", "ItemCode", "ItemName", this, "where", "ItemCode", "ItemName", "Asc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (GrdMaterial.CurrentRow.Cells[0].Value.ToString() == "BOC")
                        {
                            SC.SWComSearch("select ItemCode,ItemName,CustomerPartNo  from Tbl_Itemhd where (MainGroup='BO' or category='Component') and ItemCode not in (Select Distinct Matcode from Tbl_MaterialHt)", "Mats", "ItemCode", "Itemname", this, "where", "ItemCode", "ItemName", "Asc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (GrdMaterial.CurrentRow.Cells[0].Value.ToString() == "PKG")
                        {
                            SC.SWComSearch("select ItemCode,ItemName,CustomerPartNo  from Tbl_Itemhd where SubGroup='PK' and ItemCode not in (Select Distinct Matcode from Tbl_MaterialHt) ", "Mats", "ItemCode", "Itemname", this, "where", "ItemCode", "ItemName", "Asc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SC.SWComSearch("select ItemCode,ItemName,CustomerPartNo  from Tbl_Itemhd where MainGroup not in('BO','RM','FG') and SubGroup not in('PK') and ItemCode not in (Select Distinct Matcode from Tbl_MaterialHt)", "Mats", "ItemCode", "Itemname", this, "where", "ItemCode", "ItemName", "Asc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Category Code Should not empty");
                    }
                    break;     
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Mat":
                    Txtsearch.Text = FrmView.listvar;
                    fillsearchGrid();
                    break;
                case "RMat":
                    Txtsearch1.Text = FrmView.listvar;
                    break;
                case "Mats":
                    int RowCount = GrdMaterial.RowCount;
                    if ((GrdMaterial.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SC.SWGridCheckReapted(GrdMaterial, FrmView.listvar, 1))
                        {
                            RowCount = GrdMaterial.RowCount;
                            GrdMaterial.Rows.Add();
                            GrdMaterial.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GrdMaterial.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                            GrdMaterial.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                            ShowMaterial(RowCount - 1);
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SC.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SC.SWGridCheckReapted(GrdMaterial, FrmView.listvar, 1))
                        {
                            RowCount = GrdMaterial.RowCount;
                            GrdMaterial.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdMaterial.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                            GrdMaterial.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                            ShowMaterial(GrdMaterial.CurrentRow.Index);
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SC.strCompanyName);
                        }
                    }
                    break;

            }
        }


        private void ShowMaterial(int RowNo)
        {

            DataTable dtgrid = new DataTable();
            dtgrid = SW.SearchMaterial("Item", Convert.ToString(GrdMaterial.CurrentRow.Cells[0].Value));
            if (dtgrid.Rows.Count > 0)
            { 
                string StandName=SC.SWGet_Name("StandardName","Tbl_StandardMaster", "StandardCode",dtgrid.Rows[0]["Standard"].ToString());
                if (!string.IsNullOrEmpty(StandName))
                {
                    GrdMaterial.Rows[RowNo].Cells[7].Value = StandName.ToString();


                    DataTable Dt = new DataTable();
                    Dt = SW.SearchMaterial("SearchGrade", StandName);
                    DataGridViewComboBoxCell cbCell = (DataGridViewComboBoxCell)GrdMaterial.CurrentRow.Cells[8];
                    cbCell.DataSource = null;
                    cbCell.DataSource = Dt;
                    cbCell.ValueMember = "GradeCode";
                    cbCell.DisplayMember = "GradeName";
                }



               

                string GradName = SC.SWGet_Name("GradeName", "Tbl_GradeMAster", "GradeCode", dtgrid.Rows[0]["Grade"].ToString());
                if (!string.IsNullOrEmpty(GradName))
                {
                    GrdMaterial.Rows[RowNo].Cells[8].Value = GradName.ToString();
                }
                
                GrdMaterial.Rows[RowNo].Cells[10].Value = dtgrid.Rows[0]["Sp7"].ToString();
                GrdMaterial.Rows[RowNo].Cells[11].Value = dtgrid.Rows[0]["Sp4"].ToString();
                GrdMaterial.Rows[RowNo].Cells[12].Value = dtgrid.Rows[0]["Sp1"].ToString();
                
            }

        
        }




        private void fillsearchGrid()
        {
            ProductNo.Rows.Clear();
            DataTable InsertDt = new DataTable();
            try
            {

                DataTable Dtbank = new DataTable();
                Dtbank = SW.SearchMaterial("Select", Txtsearch.Text);
                for (int i = 0; i < Dtbank.Rows.Count; i++)
                {
                    ProductNo.Rows.Add();
                    ProductNo.Rows[i].Cells[0].Value = Dtbank.Rows[i]["MatCode"].ToString();
                    ProductNo.Rows[i].Cells[1].Value = Dtbank.Rows[i]["Matname"].ToString();
                    ProductNo.Rows[i].Cells[2].Value = Dtbank.Rows[i]["mrpitemcode"].ToString();
                    ProductNo.Rows[i].Cells[3].Value = Dtbank.Rows[i]["CategoryCode"].ToString();
                    ProductNo.Rows[i].Cells[4].Value = Dtbank.Rows[i]["CatName"].ToString();
                    ProductNo.Rows[i].Cells[5].Value = Dtbank.Rows[i]["Uom"].ToString();
                    ProductNo.Rows[i].Cells[6].Value = Dtbank.Rows[i]["Matspec"].ToString();
                    ProductNo.Rows[i].Cells[7].Value = Dtbank.Rows[i]["PurRate"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (Txtsearch.Text != "")
                {

                    DataTable selectDtData = new DataTable();
                    selectDtData = SW.InsertMaterial("S1", "", "", Txtsearch.Text, "", "", "", "", "", "", "", selectDtData, 1, 1);
                    ProductNo.Rows.Clear();
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            ProductNo.Rows.Add();
                            ProductNo.Rows[i].Cells[0].Value = selectDtData.Rows[i]["MatCode"].ToString();
                            ProductNo.Rows[i].Cells[1].Value = selectDtData.Rows[i]["Matname"].ToString();
                            ProductNo.Rows[i].Cells[2].Value = selectDtData.Rows[i]["mrpitemcode"].ToString();
                            ProductNo.Rows[i].Cells[3].Value = selectDtData.Rows[i]["CategoryCode"].ToString();
                            ProductNo.Rows[i].Cells[4].Value = selectDtData.Rows[i]["CategoryName"].ToString();
                            ProductNo.Rows[i].Cells[5].Value = selectDtData.Rows[i]["Uom"].ToString();
                            ProductNo.Rows[i].Cells[6].Value = selectDtData.Rows[i]["Matspec"].ToString();
                            ProductNo.Rows[i].Cells[7].Value = selectDtData.Rows[i]["PurRate"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("Mat");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                        Callsearch("Mat");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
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
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Mat");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Refresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            Txtsearch1.Clear();

        }

        private void Txtsearch1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RMat");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch1_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch1_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void Txtsearch1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RMat");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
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

        private void Txtsearch1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RMat");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void Process_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = SW.InsertMaterial("MatProcess", "", "", Txtsearch1.Text, "", "", "", "", "", "", "", dtL2, 1, 1);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {


                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i, 1] = dt.Rows[i - 1]["Categorycode"].ToString();
                    c1FlexGrid1[i, 2] = dt.Rows[i - 1]["CategoryName"].ToString();
                    c1FlexGrid1[i, 3] = dt.Rows[i - 1]["Matcode"].ToString();
                    c1FlexGrid1[i, 4] = dt.Rows[i - 1]["Matname"].ToString();
                    c1FlexGrid1[i, 5] = dt.Rows[i - 1]["mrpitemcode"].ToString();
                    c1FlexGrid1[i, 6] = dt.Rows[i - 1]["Uom"].ToString();
                    c1FlexGrid1[i, 7] = dt.Rows[i - 1]["Matcode"].ToString();
                    c1FlexGrid1[i, 8] = dt.Rows[i - 1]["Matspec"].ToString();
                    c1FlexGrid1[i, 9] = dt.Rows[i - 1]["Stand"].ToString();
                    c1FlexGrid1[i, 10] = dt.Rows[i - 1]["Grad"].ToString();
                    c1FlexGrid1[i, 11] = dt.Rows[i - 1]["Offcutwaste"].ToString();
                    c1FlexGrid1[i, 12] = dt.Rows[i - 1]["Length"].ToString();
                    c1FlexGrid1[i, 13] = dt.Rows[i - 1]["Width"].ToString();
                    c1FlexGrid1[i, 14] = dt.Rows[i - 1]["Thickness"].ToString();
                    c1FlexGrid1[i, 15] = dt.Rows[i - 1]["NCPB"].ToString();
                    c1FlexGrid1[i, 16] = dt.Rows[i - 1]["SectionWeight"].ToString();
                    c1FlexGrid1[i, 17] = dt.Rows[i - 1]["ComponentFinishWgt"].ToString();
                    c1FlexGrid1[i, 18] = dt.Rows[i - 1]["RMType"].ToString();
                    c1FlexGrid1[i, 19] = dt.Rows[i - 1]["PurRate"].ToString();
                    j++;
                }
                SC.SWRowHeaderNocomp(c1FlexGrid1);
            }
        }

        private void Export_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnshowAll_Click(object sender, EventArgs e)
        {
            Txtsearch.Clear();
            FillGrid1();
        }

        private void GrdMaterial_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdMaterial_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdMaterial_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            //if (GrdMaterial.CurrentCell.ColumnIndex == 7)
            //{
            //    DataTable dtGrade = null;
            //    dtGrade = SW.SearchMaterial("SearchGrade", GrdMaterial.CurrentRow.Cells[7].Selected.ToString());

            //    dataGridViewTextBoxColumn10.ValueMember = "GradeCode";
            //    dataGridViewTextBoxColumn10.DisplayMember = "GradeName";
            //    dataGridViewTextBoxColumn10.DataSource = dtGrade;
            //}
        }

        private void GrdMaterial_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMaterial.CurrentCell.ColumnIndex == 7)
                {
                   if (GrdMaterial.CurrentRow.Cells[7].Value != "")
                    {
                        int rowindex = GrdMaterial.CurrentRow.Index;
                        string Std = Convert.ToString(GrdMaterial.CurrentRow.Cells[7].Value);
                        DataTable Dt = new DataTable();
                        Dt = SW.SearchMaterial("SearchGrade", Std);
                        if (Dt.Rows.Count > 0)
                        {
                            try
                            {
                                DataGridViewComboBoxCell cbCell = (DataGridViewComboBoxCell)GrdMaterial.CurrentRow.Cells[8];
                                // cbCell.Items.Clear();
                                cbCell.DataSource = null;

                                cbCell.DataSource = Dt;
                                cbCell.ValueMember = "GradeCode";
                                cbCell.DisplayMember = "GradeName";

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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmMatMast_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SC.SetFunctionalrights("Costing", "Material Master");
                e.Cancel = true;
                SC.SWCallSave(this, "EXIT");
                SC.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdMaterial.CurrentCell.ColumnIndex == 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Mats");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
                    FrmV.Show(this);
                }

            }
            if ((int)e.KeyCode == (int)Keys.F2)
            {
                if (GrdMaterial.Rows.Count > 0)
                {
                    if (SC.ChkReverseData("This Material", "Tbl_BOMNewDt", "MaterialCode", Convert.ToString(GrdMaterial.CurrentRow.Cells[1].Value), "", "", "BOM"))
                    {
                        SC.STRowDeleteNew(GrdMaterial);
                    }
                    else
                    {
                        return;
                    }
                  
                }
            }
            else if (e.KeyCode == Keys.F3)
            {              
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdMaterial.Rows.Insert(GrdMaterial.CurrentRow.Index, DataGrid);
             }
            SC.SWRowHeaderNo(GrdMaterial);
        }

        private void GrdMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            SC.SWRowHeaderNo(GrdMaterial);
        }

        private void GrdMaterial_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdMaterial.CurrentCell.ColumnIndex == 1)
                {
                    //KeyName = ("").ToString();                        
                    Callsearch("Mats");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmMatMast");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

        }

        private void BtnCan_Click(object sender, EventArgs e)
        {

        }

        private void GrdMaterial_SelectionChanged(object sender, EventArgs e)
        {
            //if (GrdMaterial.CurrentCell.ColumnIndex == 7)
            //{
            //    if (GrdMaterial.CurrentRow.Cells[7].Value != "")
            //    {
            //        int rowindex = GrdMaterial.CurrentRow.Index;
            //        string Std = Convert.ToString(GrdMaterial.CurrentRow.Cells[7].Value);
            //        DataTable Dt = new DataTable();
            //        Dt = SW.SearchMaterial("SearchGrade", Std);
            //        if (Dt.Rows.Count > 0)
            //        {
            //            DataGridViewComboBoxCell cbCell = (DataGridViewComboBoxCell)GrdMaterial.CurrentRow.Cells[8];
            //            cbCell.DataSource = null;
            //        }
            //    }
            //}
        }

        private void GrdMaterial_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            //if (GrdMaterial.CurrentCell.ColumnIndex == 7)
            //{
            //    if (GrdMaterial.CurrentRow.Cells[7].Value != "")
            //    {
            //        int rowindex = GrdMaterial.CurrentRow.Index;
            //        string Std = Convert.ToString(GrdMaterial.CurrentRow.Cells[7].Value);
            //        DataTable Dt = new DataTable();

            //        DataGridViewComboBoxCell cbCell = (DataGridViewComboBoxCell)GrdMaterial.CurrentRow.Cells[8];
            //        // cbCell.Items.Clear();
            //        cbCell.DataSource = null;

            //        //cbCell.DataSource = Dt;
            //        //cbCell.ValueMember = "GradeCode";
            //        //cbCell.DisplayMember = "GradeName";


            //    }
            //}
        }

        private void GrdMaterial_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
        }
            
           
        

        //Reg Testing
    }
}