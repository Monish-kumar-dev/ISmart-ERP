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
    public partial class FrmCostofPacking : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable Dt1 = new DataTable();
        public FrmCostofPacking()
        {
            InitializeComponent();
        }

        private void Txtsearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (Txtsearch.Text != "")
                {
                    GrdEditCost.Rows.Clear();
                    DataTable Dtbank = new DataTable();
                    dt = BL.insertPacking("S1", TxtCustCode.Text, txtCustName.Text, TxtProductNo.Text, txtProductName.Text, Txtsearch.Text, TxtRevDate.Text, "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                            1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, 1, "", 1, 1, Dtbank);
                    int row = dt.Rows.Count;
                    for (int i = 0; i < row; i++)
                    {
                        GrdEditCost.Rows.Add();
                        GrdEditCost.Rows[i].Cells[0].Value = dt.Rows[i]["revisionno"].ToString();
                        GrdEditCost.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["revdate"]).ToString("dd/MM/yyyy");
                        GrdEditCost.Rows[i].Cells[2].Value = dt.Rows[i]["custcode"].ToString();
                        GrdEditCost.Rows[i].Cells[3].Value = dt.Rows[i]["custname"].ToString();
                        GrdEditCost.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode", dt.Rows[i]["custcode"].ToString());
                    }
                    SW.SWRowHeaderNo(GrdEditCost);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup");
            FrmView FrmV = new FrmView(this, "CostOfPack");
            FrmV.Show(this);
        }

        private void Txtsearch_Enter(object sender, EventArgs e)
        {

        }

        private void Txtsearch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroup");
                FrmView FrmV = new FrmView(this, "CostOfPack");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void Txtsearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostOfPack");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void Txtsearch_Leave(object sender, EventArgs e)
        {

        }
        protected void CodeGen()
        {
            DataTable Dtbank = new DataTable();
            DataTable InsertDt = new DataTable();
            Dtbank = BL.insertPacking("NO", "0", "0", "0", "0", "0", "0", "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                        1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, 1.0, "", 1, 1, InsertDt);
            if (Dtbank.Rows.Count > 0)
            {
                if (Dtbank.Rows[0][0].ToString() != "")
                {
                    int RevNo = Convert.ToInt32(Dtbank.Rows[0][0].ToString()) + 1;
                    TxtRevno.Text = RevNo.ToString();
                }
                else
                {
                    TxtRevno.Text = "1";
                }
            }
            else
            {
                TxtRevno.Text = "1";
            }
            TxtRevDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
             
        }

        private void tabCost_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabCost.SelectedTab.Text == "Edit")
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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


                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(Grdcost))
                    {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        //Codegen();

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

        private void Btncancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Costing", "Packing Cost");
                StrAction = "Save";
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                Grdcost.Rows.Clear();
                DtData.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                CodeGen();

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
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            for (int i = 0; i < Grdcost.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PartNo"] = Convert.ToString(Grdcost.Rows[i].Cells[0].Value);
                DRow["PartName"] = Convert.ToString(Grdcost.Rows[i].Cells[1].Value);
                DRow["Qty"] = Convert.ToString(Grdcost.Rows[i].Cells[2].Value);
                DRow["UOM"] = Convert.ToString(Grdcost.Rows[i].Cells[3].Value);
                DRow["Rate"] = Convert.ToString(Grdcost.Rows[i].Cells[4].Value);
                DRow["Amount"] = Convert.ToString(Grdcost.Rows[i].Cells[5].Value);              
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (BtnSubmit.Text == "&Submit")
            {

                DataTable dt = new DataTable();


                DtInsert = BL.insertPacking("I", TxtCustCode.Text, txtCustName.Text, TxtProductNo.Text, txtProductName.Text, TxtRevno.Text, TxtRevDate.Text, "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                        1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, Convert.ToDouble(txtCost.Text), "", 1, 1, DtAllocate);
                  
              

            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.insertPacking("U", TxtCustCode.Text, txtCustName.Text, TxtProductNo.Text, txtProductName.Text, TxtRevno.Text, TxtRevDate.Text, "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                       1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, Convert.ToDouble(txtCost.Text), "", 1, 1, DtAllocate);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                StrAction = "Save";             
                // SW.SWFormButtonStatus(this, "Save");
               
                Grdcost.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                DtAllocate.Rows.Clear();
                SW.SetFunctionalrights("Costing", "Packing Cost");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                CodeGen();
                BtnSubmit.Enabled = true;
               
            }
        }
        private void FillGrid()
        {
            try
            {
                GrdEditCost.Rows.Clear();
                DataTable Dtbank = new DataTable();
                dt = BL.insertPacking("SF", TxtCustCode.Text, txtCustName.Text, TxtProductNo.Text, txtProductName.Text, TxtRevno.Text, TxtRevDate.Text, "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                        1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, 1, "", 1, 1, Dtbank);
                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEditCost.Rows.Add();
                    GrdEditCost.Rows[i].Cells[0].Value = dt.Rows[i]["revisionno"].ToString();
                    GrdEditCost.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["revdate"]).ToString("dd/MM/yyyy");
                    GrdEditCost.Rows[i].Cells[2].Value = dt.Rows[i]["custcode"].ToString();
                    GrdEditCost.Rows[i].Cells[3].Value = dt.Rows[i]["custname"].ToString();
                    GrdEditCost.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode", dt.Rows[i]["custcode"].ToString());
                }
                SW.SWRowHeaderNo(GrdEditCost);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmCostofPacking_Load(object sender, EventArgs e)
        {
            SW.SWGridColor(Grdcost);
            SW.SWGridColor(GrdEditCost);
            CodeGen();
            SW.SetFunctionalrights("Costing", "Packing Cost");
            StrAction = "Save";

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EditGroup":
                        SW.SWComSearch("Select distinct a.revisionno,a.revdate,a.partno,a.partname,b.CustomerPartNo from Tbl_Costofpacking a inner join tbl_itemhd b on a.partno=b.ItemCode", "EditGroup", "a.revisionno", "a.revdate", this, "where", "Revision No", "Revision Date", "Desc", "a.partno", "Product No", "a.partname", "Product Name", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                        break;
                    case "EditGroup1":
                        SW.SWComSearch("Select distinct revisionno,revdate from Tbl_Costofpacking where 1=1 ", "EditGroup1", "revisionno", "revdate", this, "where", "Revision No", "Revision Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;                 
                    case "Product":
                        SW.SWComSearch("select distinct a.ProductNo,a.ProductName,a.Uom,b.CustomerPartNo from Tbl_ProductDetailsHd a inner join tbl_itemhd b on a.ProductNo=b.ItemCode", "Product", "a.ProductNo", "a.ProductName", this, "where", "Product Code", "Product Name", "Desc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;                        
                    case "Material":
                        SW.SWComSearch("Select Distinct a.Matcode,a.Matname,a.Uom,a.PurRate,b.CustomerPartNo from tbl_materialHt a inner join tbl_itemhd b on a.Matcode=b.ItemCode and CategoryCode='PKG'", "Material", "a.Matcode", "a.Matname", this, "where", "Product Code", "Product Name", "Desc", "a.Uom", "UOM", "a.PurRate", "Purchase Rate", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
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
                    case "EditGroup1":
                        txtrvno.Text = FrmView.listvar;
                        break;
                    case "Product":
                        TxtProductNo.Text = FrmView.listvar;
                        txtProductName.Text = FrmView.ListSubVar;
                        TxtCustCode.Text = FrmView.listvar;
                        txtCustName.Text = FrmView.ListSubVar;
                        break;
                    case "Material":
                        int RowCount = Grdcost.RowCount;
                        if ((Grdcost.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(Grdcost, FrmView.listvar, 0))
                            {
                                RowCount = Grdcost.RowCount;
                                Grdcost.Rows.Add();
                                Grdcost.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                Grdcost.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                Grdcost.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                Grdcost.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                Grdcost.CurrentCell = Grdcost.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Material already exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(Grdcost, FrmView.listvar, 0))
                            {
                                Grdcost.CurrentRow.Cells[0].Value = FrmView.listvar;
                                Grdcost.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                Grdcost.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                Grdcost.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                Grdcost.CurrentCell = Grdcost.CurrentRow.Cells[2];

                            }
                            else
                            {
                                MessageBox.Show("This Material already exists", SW.strCompanyName);
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
        private void calculateTotal()
        {
            if (Grdcost.Rows.Count > 0)
            {
                double Amount = 0;              
                for (int i = 0; i < Grdcost.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(Grdcost.Rows[i].Cells[2].Value) == "" || Convert.ToString(Grdcost.Rows[i].Cells[2].Value) == "null")
                    {
                        Grdcost.Rows[i].Cells[2].Value = "0.00";
                    }
                     if (Convert.ToString(Grdcost.Rows[i].Cells[4].Value) == "" || Convert.ToString(Grdcost.Rows[i].Cells[4].Value) == "null")
                    {
                        Grdcost.Rows[i].Cells[4].Value = "0.00";
                    }
                     Grdcost.Rows[i].Cells[5].Value = Convert.ToString(Convert.ToDouble(Grdcost.Rows[i].Cells[2].Value) * Convert.ToDouble(Grdcost.Rows[i].Cells[4].Value));
                     Amount = Amount + Convert.ToDouble(Grdcost.Rows[i].Cells[5].Value);
                }
                //int k = GrdCustSupplies.Rows.Count - 1;
                //Suppqty = Suppqty / k;
                txtCost.Text = Convert.ToString(Amount);
            }

        }

        private void Grdcost_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            calculateTotal();
        }

        private void Grdcost_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            calculateTotal();
        }

        private void GrdEditCost_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditCost.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdEditCost.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdEditCost.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Costing", "Packing Cost");
                    
                        //FrmCaliEntry_Activated("", e);
                        StrAction = "Update";

                        TxtRevno.Text = Convert.ToString(GrdEditCost.CurrentRow.Cells[0].Value);
                        BtnSubmit.Text = "&Update";
                      
                        DisplayHdTable(Convert.ToString(GrdEditCost.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdEditCost.CurrentRow.Cells[0].Value), "SelectDt");
                        tabCost.SelectedTab = Add;

                    }
                    else if (GrdEditCost.CurrentCell.ColumnIndex == 6)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Costing", "Packing Cost");
                     
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.insertPacking("D", TxtCustCode.Text, txtCustName.Text, TxtProductNo.Text, txtProductName.Text,Convert.ToString(GrdEditCost.CurrentRow.Cells[0].Value), TxtRevDate.Text, "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                                                        1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, 1, "", 1, 1, DeleteDtData);
                              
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

                Grdcost.Rows.Clear();
                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();
                ds = BL.insertPacking("S2", TxtCustCode.Text, txtCustName.Text, TxtProductNo.Text, txtProductName.Text, group, TxtRevDate.Text, "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                                                        1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, 1, "", 1, 1, Selectdt);
                 
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        Grdcost.Rows.Add();
                        Grdcost.Rows[i].Cells[0].Value = ds.Rows[i]["PartNo"].ToString();
                        Grdcost.Rows[i].Cells[1].Value = ds.Rows[i]["PartName"].ToString();
                        Grdcost.Rows[i].Cells[2].Value = ds.Rows[i]["Qty"].ToString();
                        Grdcost.Rows[i].Cells[3].Value = ds.Rows[i]["UOM"].ToString();
                        Grdcost.Rows[i].Cells[4].Value = ds.Rows[i]["Rate"].ToString();
                        Grdcost.Rows[i].Cells[5].Value = ds.Rows[i]["Amount"].ToString();
                        calculateTotal();  
                    }
                    SW.SWRowHeaderNo(Grdcost);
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
            ds1 = BL.insertPacking("S1", TxtCustCode.Text, txtCustName.Text, TxtProductNo.Text, txtProductName.Text, group, TxtRevDate.Text, "0", 1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, "0",
                                                        1.0, "0", 1.0, "0", 1.0, 1.0, 1.0, 1, "", 1, 1, Selectdt1);
              
            int row = ds1.Rows.Count;
            if (row > 0)
            {
                txtCost.Text = ds1.Rows[0]["totcost"].ToString();
                TxtProductNo.Text = ds1.Rows[0]["partno"].ToString();
                TxtCustCode.Text = ds1.Rows[0]["custcode"].ToString();
                txtCustName.Text = ds1.Rows[0]["custname"].ToString();
                txtProductName.Text = ds1.Rows[0]["partname"].ToString();
                TxtRevDate.Text = Convert.ToDateTime(ds1.Rows[0]["revdate"]).ToString("dd/MM/yyyy");
            }
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            Txtsearch.Clear();
            FillGrid();
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Product");
                FrmView FrmV = new FrmView(this, "CostOfPack");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void Grdcost_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(Grdcost);
        }

        private void Grdcost_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(Grdcost);
        }

        private void Grdcost_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Grdcost.CurrentCell.ColumnIndex == 0)
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostOfPack");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void Grdcost_KeyDown(object sender, KeyEventArgs e)
        {
            if (Grdcost.CurrentCell.ColumnIndex == 0)
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Material");
                    FrmView FrmV = new FrmView(this, "CostOfPack");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
           
        }

        private void Grdcost_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Grdcost.CurrentCell.ColumnIndex == 0)
            {

                Callsearch("Material");
                FrmView FrmV = new FrmView(this, "CostOfPack");
                FrmV.Show(this);
            }
        }

        private void TxtCustCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtProductNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Product");
            FrmView FrmV = new FrmView(this, "CostOfPack");
            FrmV.Show(this);
        }

        private void TxtProductNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Product");
                FrmView FrmV = new FrmView(this, "CostOfPack");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtProductNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Product");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostOfPack");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void btnexport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPack.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void btnrefresh_Click(object sender, EventArgs e)
        {
            txtrvno.Clear();
            GrdPack.Rows.Count = 1;
        }

        private void btnprocess_Click(object sender, EventArgs e)
        {
            GrdPack.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.insertPacking("CostPack", "", "", "", "", txtrvno.Text, "", "", 1, "", 2, "", 1, 1, 2, "", 1, "", 2, "", 1, 2, 3, 1, "",1,3,new DataTable());
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdPack.Rows.Add();
                    GrdPack[i, 1] = dt.Rows[i - 1]["revisionno"].ToString();
                    GrdPack[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["revdate"]).ToString("dd/MM/yyyy");
                    GrdPack[i, 3] = dt.Rows[i - 1]["ProductNo"].ToString();
                    GrdPack[i, 4] = dt.Rows[i - 1]["ProductName"].ToString();
                    GrdPack[i, 5] = dt.Rows[i - 1]["partno"].ToString();
                    GrdPack[i, 6] = dt.Rows[i - 1]["partname"].ToString();
                    GrdPack[i, 7] = dt.Rows[i - 1]["Qty"].ToString();
                    GrdPack[i, 8] = dt.Rows[i - 1]["UOM"].ToString();
                    GrdPack[i, 9] = dt.Rows[i - 1]["rate"].ToString();
                    GrdPack[i, 10] = dt.Rows[i - 1]["Amount"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(GrdPack);
            }
        }

        private void txtrvno_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup1");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostOfPack");
            FrmV.ShowDialog(this);
        }

        private void txtrvno_Enter(object sender, EventArgs e)
        {
            kl.Visible = true;
        }

        private void txtrvno_Leave(object sender, EventArgs e)
        {
            kl.Visible = false;
        }

        private void txtrvno_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EditGroup1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostOfPack");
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

        private void txtrvno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroup1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostOfPack");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

    }
}
