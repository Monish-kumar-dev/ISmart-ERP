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
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmRawMatStds : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, ShortName, TmpInc, StrMpsNo;

        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();

        public frmRawMatStds()
        {
            InitializeComponent();
            //bindMat();

        }

        private void frmRawMatStds_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Costing", "Raw Material Price Standards");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CodeGen();
            GrdFamily.Rows.Clear();
            SW.SWGridColor(GrdFamily);
            SW.SWGridColor(dataGridViewEx1);
            TxtCustCode.Focus();
            bindDrop();
            fillEditGrid();
        }

        private void bindDrop()
        {
            //DataTable dtstand = null;
            //dtstand = BL.SearchMaterial("SearchSTD", "");

            //Txtstd.ValueMember = "StandardCode";
            //Txtstd.DisplayMember = "StandardName";
            //Txtstd.DataSource = dtstand;
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "GroupCode":
                    SW.SWComSearch("select distinct CustomerGroupCode,CustomerGroupName from  Tbl_CustomerGroupMaster", "GroupCode", "CustomerGroupCode", "CustomerGroupName", this, "", "Customer Group Code", "Customer Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Category":
                    SW.SWComSearch("select CategoryCode,CategoryName from Tbl_MaterialCategory ", "Category", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Search":
                    SW.SWComSearch("select MPSNo, Approvedby, RevNo, convert(nvarchar(50),RevDate,103) as RevDate from  Tbl_RawMaterailPriceHd ", "Search", "MPSNo", "Approvedby", this, "", "MPS No", "Approved by", "Asc", "RevNo", "Revision No", "RevDate", "Revision Date", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ReNo":
                    SW.SWComSearch("select MPSNo, Approvedby, RevNo, convert(nvarchar(50),RevDate,103) as RevDate from  Tbl_RawMaterailPriceHd ", "ReNo", "MPSNo", "Approvedby", this, "", "MPS No", "Approved by", "Asc", "RevNo", "Revision No", "RevDate", "Revision Date", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Product":
                    SW.SWComSearch("select distinct  Stand,Grad,Thickness  from Tbl_MaterialHt  where Categorycode='RM' and convert(numeric(18,0),Thickness)>0 ", "Product", "Stand", "Grad", this, "where", "Standard", "Grade", "Asc", "Thickness", "Thickness", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (btnSave.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("GroupCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                        FrmV.ShowDialog(this);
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "GroupCode":
                    TxtCustCode.Text = FrmView.listvar;
                    TxtCustName.Text = FrmView.ListSubVar;
                    break;
                case "Category":
                    Txtcategorycode.Text = FrmView.listvar;
                    TxtcategoryName.Text = FrmView.ListSubVar;
                    break;
                case "Search":
                    txtEGroup.Text = FrmView.listvar;

                    break;
                case "ReNo":
                    txtrawmat.Text = FrmView.listvar;

                    break;
                case "Product":
                    GrdFamily.CurrentRow.Cells[1].Value = FrmView.listvar;
                    GrdFamily.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                    GrdFamily.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;                   
                    break;
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (btnSave.Text == "&Submit")
                {
                    Callsearch("GroupCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                    FrmV.ShowDialog(this);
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

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (btnSave.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("GroupCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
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

        private void Txtcategorycode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (btnSave.Text == "&Submit")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                    FrmV.ShowDialog(this);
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

        private void Txtcategorycode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (btnSave.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                        FrmV.ShowDialog(this);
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

        private void Txtcategorycode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (btnSave.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Category");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DataTable dtselect = null;
            DataTable Dtbank = new DataTable();
            Dtbank = BL.insertRawMaterialPriceHt("SR", TxtMpsno.Text, DrpAppby.Text, TxtRevNo.Text,
                TxtRevdate.Text, TxtCustCode.Text,
                Txtcategorycode.Text, TxtcategoryName.Text, DrpRMType.Text, DrpMaterialType.Text, TxtEffectiveFrom.Text,
                dtselect, "", 1, 1);
            GrdFamily.Rows.Clear();
            if (Dtbank.Rows.Count > 0)
            {
                GrdFamily.Rows.Clear();
                for (int i = 0; i <= Dtbank.Rows.Count - 1; i++)
                {
                    GrdFamily.Rows.Add();
                    GrdFamily.Rows[i].Cells[0].Value = Dtbank.Rows[i]["ThickandDesc"].ToString();
                    GrdFamily.Rows[i].Cells[2].Value = Dtbank.Rows[i]["Grade"].ToString();
                    GrdFamily.Rows[i].Cells[1].Value = Dtbank.Rows[i]["Standards"].ToString();
                    GrdFamily.Rows[i].Cells[3].Value = Dtbank.Rows[i]["Thickness"].ToString();
                    GrdFamily.Rows[i].Cells[4].Value = Dtbank.Rows[i]["ExWorkPrice"].ToString();
                    //  GrdFamily.Rows[i].Cells[5].Value = Dtbank.Rows[i]["SupplierName"].ToString();
                    GrdFamily.Rows[i].Cells[6].Value = Dtbank.Rows[i]["ExWorkPrice"].ToString();
                    GrdFamily.Rows[i].Cells[7].Value = Dtbank.Rows[i]["ExWorkPrice"].ToString();
                    GrdFamily.Rows[i].Cells[8].Value = Dtbank.Rows[i]["EDPer"].ToString();
                    //GrdFamily.Rows[i].Cells[10].Value = Dtbank.Rows[i]["CESSPer"].ToString();
                    //GrdFamily.Rows[i].Cells[12].Value = Dtbank.Rows[i]["SHCessPer"].ToString();
                    //GrdFamily.Rows[i].Cells[14].Value = Dtbank.Rows[i]["VATPer"].ToString();
                    //GrdFamily.Rows[i].Cells[16].Value = Dtbank.Rows[i]["CSTPer"].ToString();
                    GrdFamily.Rows[i].Cells[18].Value = Dtbank.Rows[i]["Packing"].ToString();
                    GrdFamily.Rows[i].Cells[19].Value = Dtbank.Rows[i]["Handling"].ToString();
                    GrdFamily.Rows[i].Cells[20].Value = Dtbank.Rows[i]["Transport"].ToString();
                    GrdFamily.Rows[i].Cells[23].Value = TxtEffectiveFrom.Text;
                    GrdFamily.Rows[i].Cells[21].Value = Dtbank.Rows[i]["ExWorkPrice"].ToString();

                }

            }

        }

        protected void CodeGen()
        {

            DataTable Dt2 = new DataTable();
            Dt2 = BL.SearchRawMaterialPriceHt("No", TxtMpsno.Text);
            // Txtcategorycode.Text = "RM";
            // TxtcategoryName.Text = "Raw Materials";
            if (Dt2.Rows.Count > 0)
            {
                if (Dt2.Rows[0][0].ToString() != "")
                {
                    int RevNo = Convert.ToInt32(Dt2.Rows[0][0].ToString()) + 1;
                    TxtRevNo.Text = RevNo.ToString();
                    int MpsNo = Convert.ToInt32(Dt2.Rows[0][0].ToString()) + 1;
                    TxtMpsno.Text = MpsNo.ToString();
                }
                else
                {
                    TxtRevNo.Text = "1";
                    TxtMpsno.Text = "1";
                }
            }
            else
            {
                TxtRevNo.Text = "1";
                TxtMpsno.Text = "1";
            }
            TxtRevdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void btnSave_Click(object sender, EventArgs e)
        {
            try
            {

                if (btnSave.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }


                if (SW.ValidateForm(this))
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
                StrFlagtype = "I";
                Save(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "U";
                Save(StrFlagtype);
            }
        }

        public void Save(string StrMpsNo)
        {            
            try
            {
                DataTable Dtbank = new DataTable();
                DataTable DtInsert = new DataTable();
                DataTable Dt = new DataTable();
                DataRow Dr = null;
                Dt.Columns.Add(new DataColumn("Sno", typeof(int)));
                Dt.Columns.Add(new DataColumn("MPSNo", typeof(string)));
                Dt.Columns.Add(new DataColumn("ThickandDesc", typeof(string)));
                Dt.Columns.Add(new DataColumn("Standards", typeof(string)));
                Dt.Columns.Add(new DataColumn("Grade", typeof(string)));
                Dt.Columns.Add(new DataColumn("Thickness", typeof(string)));
                Dt.Columns.Add(new DataColumn("Oldrate", typeof(string)));
                Dt.Columns.Add(new DataColumn("SupplierName", typeof(string)));
                Dt.Columns.Add(new DataColumn("ExWorkPrice", typeof(string)));
                Dt.Columns.Add(new DataColumn("AssessableValue", typeof(string)));
                Dt.Columns.Add(new DataColumn("EDPer", typeof(string)));
                Dt.Columns.Add(new DataColumn("EDAmt", typeof(string)));
                Dt.Columns.Add(new DataColumn("CESSPer", typeof(string)));
                Dt.Columns.Add(new DataColumn("CESSAmt", typeof(string)));
                Dt.Columns.Add(new DataColumn("SHCessPer", typeof(string)));
                Dt.Columns.Add(new DataColumn("SHCessPerAmt", typeof(string)));
                Dt.Columns.Add(new DataColumn("VATPer", typeof(string)));
                Dt.Columns.Add(new DataColumn("VATAmt", typeof(string)));
                Dt.Columns.Add(new DataColumn("CSTPer", typeof(string)));
                Dt.Columns.Add(new DataColumn("CSTAmt", typeof(string)));
                Dt.Columns.Add(new DataColumn("Packing", typeof(string)));
                Dt.Columns.Add(new DataColumn("Handling", typeof(string)));
                Dt.Columns.Add(new DataColumn("Transport", typeof(string)));
                Dt.Columns.Add(new DataColumn("ForDestAfterTax", typeof(string)));
                Dt.Columns.Add(new DataColumn("ForDestBeforeTax", typeof(string)));
                Dt.Columns.Add(new DataColumn("EffectiveFrom", typeof(string)));

                for (int i = 0; i < GrdFamily.Rows.Count - 1; i++)
                {
                    if (GrdFamily.Rows[i].Cells[0].Value != "0" && GrdFamily.Rows[i].Cells[1].Value != "")
                    {
                        Dr = Dt.NewRow();
                        Dr["Sno"] = i + 1;
                        Dr["MPSNo"] = TxtMpsno.Text;
                        Dr["ThickandDesc"] = GrdFamily.Rows[i].Cells[0].Value;
                        Dr["Standards"] = GrdFamily.Rows[i].Cells[1].Value;
                        Dr["Grade"] = GrdFamily.Rows[i].Cells[2].Value;
                        Dr["Thickness"] = GrdFamily.Rows[i].Cells[3].Value;
                        Dr["Oldrate"] = GrdFamily.Rows[i].Cells[4].Value;
                        Dr["ExWorkPrice"] = GrdFamily.Rows[i].Cells[6].Value;
                        Dr["AssessableValue"] = GrdFamily.Rows[i].Cells[7].Value;
                        Dr["Packing"] = GrdFamily.Rows[i].Cells[18].Value;
                        Dr["Handling"] = GrdFamily.Rows[i].Cells[19].Value;
                        Dr["Transport"] = GrdFamily.Rows[i].Cells[20].Value;
                        Dr["ForDestBeforeTax"] = GrdFamily.Rows[i].Cells[21].Value;                        
                        Dr["EffectiveFrom"] = Convert.ToString(GrdFamily.Rows[i].Cells[23].Value == "" ? "1900/01/01" : GrdFamily.Rows[i].Cells[23].Value);                                              
                        Dt.Rows.Add(Dr);
                        DtInsert = Dt;
                    }
                }

                dt = BL.insertRawMaterialPriceHt(StrMpsNo, TxtMpsno.Text, DrpAppby.Text, TxtRevNo.Text, TxtRevdate.Text, TxtCustCode.Text, Txtcategorycode.Text, TxtcategoryName.Text, DrpRMType.Text, DrpMaterialType.Text, TxtEffectiveFrom.Text, DtInsert, "", 1, 1);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    fillEditGrid();
                    GrdFamily.Rows.Clear();
                    // GrdEditGroup.Rows.Clear();
                    SW.SetFunctionalrights("Costing", "Raw Material Price Standards");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    CodeGen();

                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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

        private void dataGridViewEx1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(dataGridViewEx1.CurrentRow.Cells[0].Value) != "" || Convert.ToString(dataGridViewEx1.CurrentRow.Cells[0].Value) != null)
                {
                    DataTable Dt = new DataTable();
                    DataTable Dtbank = new DataTable();
                    DataTable DtGrid = new DataTable();
                    Dt = null;
                    string ErrorResult = "";
                    StrMpsNo = dataGridViewEx1.CurrentRow.Cells[0].Value.ToString();
                    if (dataGridViewEx1.CurrentCell.ColumnIndex == 10)
                    {
                        SW.SetFunctionalrights("Costing", "Raw Material Price Standards");
                        StrAction = "Update";
                        btnSave.Text = "Update";
                        Dtbank = BL.SearchRawMaterialPriceHt("SE", dataGridViewEx1.CurrentRow.Cells[0].Value.ToString());
                        DtGrid = BL.SearchRawMaterialPriceHt("S1", dataGridViewEx1.CurrentRow.Cells[0].Value.ToString());
                        fillEditGrid(Dtbank, DtGrid);
                        TblCtrlPrdFamilyMaster.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (dataGridViewEx1.CurrentCell.ColumnIndex == 11)
                    {
                        SW.SetFunctionalrights("Costing", "Raw Material Price Standards");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            DtGrid = BL.SearchRawMaterialPriceHt("D", dataGridViewEx1.CurrentRow.Cells[0].Value.ToString());
                            ErrorResult = BL.checkErrorinDatatable(Dt);
                            if (ErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (ErrorResult == "No Error")
                            {
                                MessageBox.Show("" + Dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                fillEditGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + ErrorResult.ToString());
                            }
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

        public void fillEditGrid()
        {
            DataTable InsertDt = new DataTable();
            try
            {
                DataTable dtselect = new DataTable();
                DataTable Dtbank = new DataTable();
                Dtbank = BL.SearchRawMaterialPriceHt("S", "");
                dataGridViewEx1.Rows.Clear();
                for (int i = 0; i < Dtbank.Rows.Count; i++)
                {
                    dataGridViewEx1.Rows.Add();
                    dataGridViewEx1.Rows[i].Cells[0].Value = Dtbank.Rows[i]["MPSNo"].ToString();
                    dataGridViewEx1.Rows[i].Cells[1].Value = Dtbank.Rows[i]["Approvedby"].ToString();
                    dataGridViewEx1.Rows[i].Cells[2].Value = Dtbank.Rows[i]["RevNo"].ToString();
                    dataGridViewEx1.Rows[i].Cells[3].Value = Dtbank.Rows[i]["RevDate"].ToString();
                    // dataGridViewEx1.Rows[i].Cells[4].Value = Dtbank.Rows[i]["GrpCode"].ToString();
                    //dataGridViewEx1.Rows[i].Cells[5].Value = Dtbank.Rows[i]["GrpName"].ToString();
                    dataGridViewEx1.Rows[i].Cells[6].Value = Dtbank.Rows[i]["Categorycode"].ToString();
                    dataGridViewEx1.Rows[i].Cells[7].Value = Dtbank.Rows[i]["Categoryname"].ToString();
                    dataGridViewEx1.Rows[i].Cells[8].Value = Dtbank.Rows[i]["RMType"].ToString();
                    dataGridViewEx1.Rows[i].Cells[9].Value = Dtbank.Rows[i]["MaterialType"].ToString();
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

        public void bindMat()
        {
            try
            {
                DataSet DtSearch = new DataSet();
                DtSearch = BL.SelectSearch("", "RMSpecification", "");
                DrpMaterialType.Items.Clear();
                int i = 0;
                if (DtSearch.Tables[0].Rows.Count > 0)
                {
                    while (i < DtSearch.Tables[0].Rows.Count)
                    {
                        DrpMaterialType.Items.Add(DtSearch.Tables[0].Rows[i]["Material Shape"]);
                        i++;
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

        public void fillEditGrid(DataTable dt, DataTable dtGrid)
        {
            if (dt.Rows.Count > 0)
            {
                TxtMpsno.Text = dt.Rows[0]["MPSNo"].ToString();
                DrpAppby.Text = dt.Rows[0]["Approvedby"].ToString();
                TxtRevNo.Text = dt.Rows[0]["RevNo"].ToString();
                TxtRevdate.Text = dt.Rows[0]["RevDate"].ToString();
                TxtCustCode.Text = dt.Rows[0]["GrpCode"].ToString();
                TxtCustName.Text = dt.Rows[0]["MainGroupName"].ToString();
                //Txtcategorycode.Text = dt.Rows[0]["Categorycode"].ToString();
                //TxtcategoryName.Text = dt.Rows[0]["Categoryname"].ToString();
                DrpRMType.Text = dt.Rows[0]["RMType"].ToString();
                DrpMaterialType.Text = dt.Rows[0]["MaterialType"].ToString();
                TxtEffectiveFrom.Text = Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy");
            }
            if (dtGrid.Rows.Count > 0)
            {
                GrdFamily.Rows.Clear();
                for (int i = 0; i < dtGrid.Rows.Count; i++)
                {
                    GrdFamily.Rows.Add();
                    GrdFamily.Rows[i].Cells[0].Value = dtGrid.Rows[i]["ThickandDesc"].ToString();
                    GrdFamily.Rows[i].Cells[1].Value = dtGrid.Rows[i]["Standards"].ToString();

                    ////DataGridViewComboBoxCell cbGrade = (DataGridViewComboBoxCell)GrdFamily.Rows[i].Cells[2];
                    ////cbGrade.DataSource = null;
                    ////DataTable Dt = new DataTable();
                    ////Dt = BL.SearchMaterial("SearchGrade", dtGrid.Rows[i]["Standards"].ToString());
                    ////cbGrade.DataSource = Dt;
                    ////cbGrade.ValueMember = "GradeCode";
                    ////cbGrade.DisplayMember = "GradeName";

                    GrdFamily.Rows[i].Cells[2].Value = dtGrid.Rows[i]["Grade"].ToString();
                    GrdFamily.Rows[i].Cells[3].Value = dtGrid.Rows[i]["Thickness"].ToString();
                    GrdFamily.Rows[i].Cells[4].Value = dtGrid.Rows[i]["Oldrate"].ToString();
                    GrdFamily.Rows[i].Cells[6].Value = dtGrid.Rows[i]["ExWorkPrice"].ToString();
                    GrdFamily.Rows[i].Cells[7].Value = dtGrid.Rows[i]["AssessableValue"].ToString();
                    GrdFamily.Rows[i].Cells[18].Value = dtGrid.Rows[i]["Packing"].ToString();
                    GrdFamily.Rows[i].Cells[19].Value = dtGrid.Rows[i]["Handling"].ToString();
                    GrdFamily.Rows[i].Cells[20].Value = dtGrid.Rows[i]["Transport"].ToString();
                    GrdFamily.Rows[i].Cells[21].Value = dtGrid.Rows[i]["ForDestBeforeTax"].ToString();
                    GrdFamily.Rows[i].Cells[23].Value =Convert.ToDateTime(dtGrid.Rows[i]["EffectiveFrom"]).ToString("dd/MM/yyyy");
                }
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            DateTime result = DTP1.Value;
            TxtEffectiveFrom.Text = result.ToString("dd/MM/yyyy");
        }

        private void txtEGroup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (btnSave.Text == "&Submit")
                //{
                Callsearch("Search");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                FrmV.ShowDialog(this);
                // }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEGroup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (btnSave.Text == "&Submit")
                //{
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Search");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                //}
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

        private void txtEGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (btnSave.Text == "&Submit")
                //{
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Search");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                // }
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

        private void BtnSearch_Click(object sender, EventArgs e)
        {

            try
            {
                DataTable dtselect = new DataTable();
                DataTable DtSearch = new DataTable();
                DtSearch = BL.SearchRawMaterialPriceHt("SE", txtEGroup.Text);
                dataGridViewEx1.Rows.Clear();
                for (int i = 0; i < DtSearch.Rows.Count; i++)
                {
                    dataGridViewEx1.Rows.Add();
                    dataGridViewEx1.Rows[i].Cells[0].Value = DtSearch.Rows[i]["MPSNo"].ToString();
                    dataGridViewEx1.Rows[i].Cells[1].Value = DtSearch.Rows[i]["Approvedby"].ToString();
                    dataGridViewEx1.Rows[i].Cells[2].Value = DtSearch.Rows[i]["RevNo"].ToString();
                    dataGridViewEx1.Rows[i].Cells[3].Value = DtSearch.Rows[i]["RevDate"].ToString();
                    dataGridViewEx1.Rows[i].Cells[4].Value = DtSearch.Rows[i]["GrpCode"].ToString();
                    dataGridViewEx1.Rows[i].Cells[5].Value = DtSearch.Rows[i]["MainGroupName"].ToString();
                    //dataGridViewEx1.Rows[i].Cells[6].Value = DtSearch.Rows[i]["Categorycode"].ToString();
                    //dataGridViewEx1.Rows[i].Cells[7].Value = DtSearch.Rows[i]["Categoryname"].ToString();
                    dataGridViewEx1.Rows[i].Cells[8].Value = DtSearch.Rows[i]["RMType"].ToString();
                    dataGridViewEx1.Rows[i].Cells[9].Value = DtSearch.Rows[i]["MaterialType"].ToString();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            txtEGroup.Clear();
            fillEditGrid();
        }

        private void TblCtrlPrdFamilyMaster_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlPrdFamilyMaster.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    btnSave.Text = "&Submit";
                    fillEditGrid();
                }
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    GrdFamily.Rows.Clear();
                    StrAction = "Save";
                    btnSave.Text = "&Submit";
                    TxtCustCode.Focus();
                    CodeGen();
                }
                //else
                //{
                //    CodeGen();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Costing", "Raw Material Price Standards");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdFamily.Rows.Clear();
                    StrAction = "Save";
                    btnSave.Text = "&Submit";
                    TxtCustCode.Focus();
                    CodeGen();

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            DateTime result1 = DTP2.Value;
            TxtRevdate.Text = result1.ToString("dd/MM/yyyy");
        }

        private void GrdFamily_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdFamily);
        }

        private void dataGridViewEx1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(dataGridViewEx1);
        }

        private void DrpMaterialType_Enter(object sender, EventArgs e)
        {
            //bindMat();
        }

        private void GrdFamily_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            Digit();
            double ExWorkprice = 0;
            double Packing = 0;
            double Handling = 0;
            double Transport = 0;
            double PriceBeforeModvat = 0;
            if ((e.ColumnIndex == 6) || (e.ColumnIndex == 18) || (e.ColumnIndex == 19) || (e.ColumnIndex == 20))
            {
                ExWorkprice = Convert.ToDouble(GrdFamily.Rows[e.RowIndex].Cells[6].Value.ToString());
                GrdFamily.Rows[e.RowIndex].Cells[7].Value = ExWorkprice;
                Packing = Convert.ToDouble(GrdFamily.Rows[e.RowIndex].Cells[18].Value.ToString());
                Handling = Convert.ToDouble(GrdFamily.Rows[e.RowIndex].Cells[19].Value.ToString());
                Transport = Convert.ToDouble(GrdFamily.Rows[e.RowIndex].Cells[20].Value.ToString());
                PriceBeforeModvat = (ExWorkprice + Packing + Handling + Transport);
                GrdFamily.Rows[e.RowIndex].Cells[21].Value = PriceBeforeModvat;

            }
            else if (e.ColumnIndex == 1)
            {
                string Std = Convert.ToString(GrdFamily.CurrentRow.Cells[1].Value);
                DataTable Dt = new DataTable();
                Dt = BL.SearchMaterial("SearchGrade", Std);
                if (Dt.Rows.Count > 0)
                {
                    DataGridViewComboBoxCell cbGrade = (DataGridViewComboBoxCell)GrdFamily.CurrentRow.Cells[2];

                    cbGrade.DataSource = null;
                    cbGrade.DataSource = Dt;
                    cbGrade.ValueMember = "GradeCode";
                    cbGrade.DisplayMember = "GradeName";
                }
            }
        }

        private void Digit()
        {
            if (Convert.ToString(GrdFamily.CurrentRow.Cells[18].Value) == "")
            {
                GrdFamily.CurrentRow.Cells[18].Value = "0.00";
            }
            if (Convert.ToString(GrdFamily.CurrentRow.Cells[19].Value) == "")
            {
                GrdFamily.CurrentRow.Cells[19].Value = "0.00";
            }
            if (Convert.ToString(GrdFamily.CurrentRow.Cells[20].Value) == "")
            {
                GrdFamily.CurrentRow.Cells[20].Value = "0.00";
            }

        }

        private void btnexport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                Grdrawmat.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void btnrefresh_Click(object sender, EventArgs e)
        {
            txtrawmat.Clear();
            Grdrawmat.Rows.Count = 1;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Grdrawmat.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.insertRawMaterialPriceHt("RawMate", "", "", txtrawmat.Text, "", "", "", "", "", "", "", new DataTable(), "", 1, 3);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    Grdrawmat.Rows.Add();
                    Grdrawmat[i, 1] = dt.Rows[i - 1]["MPSNo"].ToString();
                    Grdrawmat[i, 2] = dt.Rows[i - 1]["Approvedby"].ToString();
                    Grdrawmat[i, 3] = dt.Rows[i - 1]["RevNo"].ToString();
                    Grdrawmat[i, 4] = Convert.ToDateTime(dt.Rows[i - 1]["RevDate"]).ToString("dd/MM/yyyy");
                    Grdrawmat[i, 5] = dt.Rows[i - 1]["GrpCode"].ToString();
                    Grdrawmat[i, 6] = dt.Rows[i - 1]["GrpName"].ToString();
                    Grdrawmat[i, 7] = dt.Rows[i - 1]["MaterialType"].ToString();
                    Grdrawmat[i, 8] = dt.Rows[i - 1]["RMType"].ToString();
                    Grdrawmat[i, 9] = dt.Rows[i - 1]["ThickandDesc"].ToString();
                    Grdrawmat[i, 10] = dt.Rows[i - 1]["Standards"].ToString();
                    Grdrawmat[i, 11] = dt.Rows[i - 1]["Grade"].ToString();
                    Grdrawmat[i, 12] = dt.Rows[i - 1]["Thickness"].ToString();
                    Grdrawmat[i, 13] = dt.Rows[i - 1]["Oldrate"].ToString();
                    Grdrawmat[i, 14] = dt.Rows[i - 1]["ExWorkPrice"].ToString();
                    Grdrawmat[i, 15] = dt.Rows[i - 1]["AssessableValue"].ToString();
                    Grdrawmat[i, 16] = dt.Rows[i - 1]["Packing"].ToString();
                    Grdrawmat[i, 17] = dt.Rows[i - 1]["Handling"].ToString();
                    Grdrawmat[i, 18] = dt.Rows[i - 1]["Transport"].ToString();
                    Grdrawmat[i, 19] = dt.Rows[i - 1]["ForDestBeforeTax"].ToString();
                    if (Convert.ToString(dt.Rows[i - 1]["EffectiveFrom"]) == "01/01/1900 12:00:00 AM" || Convert.ToString(dt.Rows[i - 1]["EffectiveFrom"]) == "")
                    {
                        Grdrawmat[i, 20] = "";
                    }
                    else
                    {
                        Grdrawmat[i, 20] = Convert.ToDateTime(dt.Rows[i - 1]["EffectiveFrom"]).ToString("dd/MM/yyyy");
                    }
                    //Grdrawmat[i, 20] = dt.Rows[i - 1]["EffectiveFrom"].ToString();
                    //Grdrawmat[i, 21] = dt.Rows[i - 1]["Cost"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(Grdrawmat);
            }
        }

        private void txtrawmat_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ReNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
            FrmV.ShowDialog(this);
        }

        private void txtrawmat_Enter(object sender, EventArgs e)
        {
            kl.Visible = true;
        }

        private void txtrawmat_Leave(object sender, EventArgs e)
        {
            kl.Visible = false;
        }

        private void txtrawmat_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ReNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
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

        private void txtrawmat_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ReNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void frmRawMatStds_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Costing", "Raw Material Price Standards");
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

        private void GrdFamily_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdFamily.CurrentCell.ColumnIndex == 0)
                {

                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFamily_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFamily.CurrentCell.ColumnIndex == 0)
            {
                label17.Visible = true;
            }
        }

        private void GrdFamily_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFamily.CurrentCell.ColumnIndex == 0)
            {
                label17.Visible = false;
            }
        }

        private void GrdFamily_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (GrdFamily.CurrentCell.ColumnIndex == 0)
                {

                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                    FrmV.Show(this);
                }

                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void GrdFamily_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdFamily.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmRawMatStd");
                        FrmV.Show(this);
                        e.Handled = true;
                    }


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEGroup_TextChanged(object sender, EventArgs e)
        {
            DataTable InsertDt1 = new DataTable();
            try
            {
                DataTable dtselect1 = new DataTable();
                DataTable Dtbank1 = new DataTable();
                Dtbank1 = BL.SearchRawMaterialPriceHt("S2", txtEGroup.Text);
                dataGridViewEx1.Rows.Clear();
                for (int i = 0; i < Dtbank1.Rows.Count; i++)
                {
                    dataGridViewEx1.Rows.Add();
                    dataGridViewEx1.Rows[i].Cells[0].Value = Dtbank1.Rows[i]["MPSNo"].ToString();
                    dataGridViewEx1.Rows[i].Cells[1].Value = Dtbank1.Rows[i]["Approvedby"].ToString();
                    dataGridViewEx1.Rows[i].Cells[2].Value = Dtbank1.Rows[i]["RevNo"].ToString();
                    dataGridViewEx1.Rows[i].Cells[3].Value = Dtbank1.Rows[i]["RevDate"].ToString();
                    // dataGridViewEx1.Rows[i].Cells[4].Value = Dtbank.Rows[i]["GrpCode"].ToString();
                    //dataGridViewEx1.Rows[i].Cells[5].Value = Dtbank.Rows[i]["GrpName"].ToString();
                    dataGridViewEx1.Rows[i].Cells[6].Value = Dtbank1.Rows[i]["Categorycode"].ToString();
                    dataGridViewEx1.Rows[i].Cells[7].Value = Dtbank1.Rows[i]["Categoryname"].ToString();
                    dataGridViewEx1.Rows[i].Cells[8].Value = Dtbank1.Rows[i]["RMType"].ToString();
                    dataGridViewEx1.Rows[i].Cells[9].Value = Dtbank1.Rows[i]["MaterialType"].ToString();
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


    }
}
