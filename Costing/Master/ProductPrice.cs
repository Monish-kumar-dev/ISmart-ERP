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
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class ProductPrice : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, Location = "";

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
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
            base.WndProc(ref m);
        }

        public ProductPrice()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Customer":
                        if (TxtPrdNo.Text != "")
                        {
                            SW.SWComSearch("Select distinct a.customergroupcode,CustomerGroupName from Tbl_CustomerGroupMaster a ,Tbl_CustItemDt b where a.CustomerCode=b.CustomerCode and itemcode='" + TxtPrdNo.Text + "' and a.CustomerGroupCode+b.ItemCode not in(Select CustomerGroupCode+ProductNo from tbl_productdetailsdt)", "Customer", "customergroupcode", "customergroupName", this, "where", "Customer Group Code", "Customer Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct a.customergroupcode,CustomerGroupName from Tbl_CustomerGroupMaster a ,Tbl_CustItemDt b where a.CustomerCode=b.CustomerCode and a.CustomerGroupCode+b.ItemCode not in(Select CustomerGroupCode+ProductNo from tbl_productdetailsdt)", "Customer", "customergroupcode", "customergroupName", this, "where", "Customer Group Code", "Customer Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                  
                        }
                            break;

                    case "UOM":
                        SW.SWComSearch("select distinct UomCode,UomName from tbl_uom", "UOM", "UomCode", "UomName", this, "", "UOM Code", "UOM Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ItemDetails":
                        if (TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("Select distinct b.ItemCode,c.ItemName,c.CustomerPartNo from Tbl_CustomerGroupMaster a ,Tbl_CustItemDt b,Tbl_ItemHd c where a.CustomerCode=b.CustomerCode and b.Itemcode=c.ItemCode and b.CustomerCode in( Select Distinct CustomerCode from Tbl_CustomerGroupMaster where CustomerGroupCode='" + TxtCustCode.Text + "') and a.CustomerGroupCode+b.ItemCode not in(Select CustomerGroupCode+ProductNo from tbl_productdetailsdt)", "ItemDetails", "b.ItemCode", "c.itemName", this, "where", "Item Code", "Item Name", "Asc", "C.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct b.ItemCode,c.ItemName,c.CustomerPartNo from Tbl_CustomerGroupMaster a,Tbl_CustItemDt b,Tbl_ItemHd c where a.CustomerCode=b.CustomerCode and b.Itemcode=c.ItemCode and a.CustomerGroupCode+b.ItemCode not in(Select CustomerGroupCode+ProductNo from tbl_productdetailsdt) ", "ItemDetails", "b.ItemCode", "c.itemName", this, "where", "Item Code", "Item Name", "Asc", "C.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                  
                        }
                        break;

                    case "ProductFamily":
                        SW.SWComSearch("select distinct FamilyCode,FamilyName from Tbl_ProductFamily", "ProductFamily", "FamilyCode", "FamilyName", this, "", "Family Code", "Family Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ProductNoEdit":
                        SW.SWComSearch("select distinct ProductNo,ProductName,a.CustomerCode,b.CustomerGroupName from Tbl_ProductDetailsHd a,Tbl_CustomerGroupMaster b where a.CustomerCode=b.CustomerGroupCode ", "ProductNoEdit", "ProductNo", "ProductName", this, "where", "Product No", "Product Name", "Asc", "a.CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ProductNoRpt":
                        SW.SWComSearch("select distinct ProductNo,ProductName,a.CustomerCode,b.CustomerGroupName from Tbl_ProductDetailsHd a,Tbl_CustomerGroupMaster b where a.CustomerCode=b.CustomerGroupCode ", "ProductNoRpt", "ProductNo", "ProductName", this, "", "Product No", "Product Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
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
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Customer":
                    TxtCustCode.Text = FrmView.listvar;
                    TxtCustName.Text = FrmView.ListSubVar;
                    txtProductFamilyCode.Text = SW.SWGet_Name("FamilyCode", "Tbl_ProductFamily", "GrpCode", FrmView.listvar);
                    txtPrdFamilyName.Text = SW.SWGet_Name("FamilyName", "Tbl_ProductFamily", "GrpCode", FrmView.listvar);
                     //Location = FrmView.ListSubVar1;
                    //for (int i = 0; i < GrdTax.RowCount - 1; i++)
                    //{
                    //    GrdTax.Rows[i].Cells[0].Value = Location;
                    //}
                    break;

                case "UOM":
                    TxtUomCode.Text = FrmView.listvar;
                    TxtUomName.Text = FrmView.ListSubVar;
                    break;

                case "ItemDetails":
                    TxtPrdNo.Text = FrmView.listvar;
                    TxtPrdName.Text = FrmView.ListSubVar;
                    TxtCustPartNo.Text = FrmView.ListSubVar1;
                    TxtUomCode.Text = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    TxtUomName.Text = SW.SWGet_Name("UOMName", "Tbl_uom", "UOMCode", TxtUomCode.Text);
                    break;

                case "ProductFamily":
                    txtPrdFamilyCode.Text = FrmView.listvar;
                    txtPrdFamilyName.Text = FrmView.ListSubVar;
                    break;
                case "ProductNoEdit":
                    txtEGroup.Text = FrmView.listvar;
                    button2_Click(new object(), new EventArgs());
                    break;

                //case "ProductNoRpt":
                //    txtGrpCodeSrch.Text = FrmView.listvar;
                //    button2_Click(new object(), new EventArgs());
                //    break;

            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Customer");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
            FrmV.ShowDialog(this);
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtUomName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("UOM");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
            FrmV.ShowDialog(this);
        }

        private void TxtUomName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("UOM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtUomName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("UOM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtFinishWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtFinishWeight.Text, e);
        }

        private void TxtPaint_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPaint.Text, e);
        }

        private void TxtPhost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPhost.Text, e);
        }

        private void txtPrdFamilyName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductFamily");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
            FrmV.ShowDialog(this);
        }

        private void txtPrdFamilyName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductFamily");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtPrdFamilyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProductFamily");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void GrdProductVM_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdProductVM.CurrentCell.ColumnIndex == 1)
            {
                GrdProductVM.Rows.Add();
            }
            if (GrdProductVM.CurrentCell.ColumnIndex == 2)
            {
                SW.STRowDelete(GrdProductVM);
            }

        }

        private void GrdTax_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdTax, 0, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdTax);
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdTax.Rows.Insert(GrdTax.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdTax);
        }

        private void ProductPrice_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWGridColor(GrdProductVM);
            SW.SWRowHeaderNo(GrdProductVM);
            SW.SWGridColor(GrdEditGroup);
            SW.SWRowHeaderNo(GrdEditGroup);
            SW.SWGridColor(GrdTax);
            SW.SWRowHeaderNo(GrdTax);
            SW.SetFunctionalrights("Costing", "Product Price");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
        }

        private void TxtPrdName_KeyPress(object sender, KeyPressEventArgs e)
        {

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
                    if (StrAction == "Save")
                    {
                        string ProductNo = SW.SWGet_NameThree("ProductNo", "Tbl_ProductDetailsHd", "ProductNo", TxtPrdNo.Text, "CustomerCode", TxtCustCode.Text, "ExportDomestic", Cmbexport.Text);
                        if (!string.IsNullOrEmpty(ProductNo))
                        {
                            MessageBox.Show("Part No already exist for this customer", SW.strCompanyName);
                            return;
                        }
                    }
                    //for (int i = 0; i < GrdTax.Rows.Count - 1; i++)
                    //{
                    //    if (Convert.ToDouble(GrdTax.Rows[i].Cells[7].Value) > 100)
                    //    {
                    //        MessageBox.Show("ED% should not be greater than 100");
                    //        GrdTax.Rows[i].Cells[7].Value = 0;
                    //        return;
                    //    }
                    //    if (Convert.ToDouble(GrdTax.Rows[i].Cells[9].Value) > 100)
                    //    {
                    //        MessageBox.Show("Cess% should not be greater than 100");
                    //        GrdTax.Rows[i].Cells[9].Value = 0;
                    //        return;
                    //    }
                    //    if (Convert.ToDouble(GrdTax.Rows[i].Cells[11].Value) > 100)
                    //    {
                    //        MessageBox.Show("SH Cess% should not be greater than 100");
                    //        GrdTax.Rows[i].Cells[11].Value = 0;
                    //        return;
                    //    }
                    //    if (Convert.ToDouble(GrdTax.Rows[i].Cells[14].Value) > 100)
                    //    {
                    //        MessageBox.Show("VAT% should not be greater than 100");
                    //        GrdTax.Rows[i].Cells[14].Value = 0;
                    //        return;
                    //    }
                    //    if (Convert.ToDouble(GrdTax.Rows[i].Cells[16].Value) > 100)
                    //    {
                    //        MessageBox.Show("CST% should not be greater than 100");
                    //        GrdTax.Rows[i].Cells[16].Value = 0;
                    //        return;
                    //    }
                    //}

                    if (SW.SWGridValidate(GrdProductVM) && SW.SWGridValidate(GrdTax))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        public void ChangeRecord(String StrAction)
        {

            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "I";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "U";
                InsertTable(StrFlagtype);
            }

        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                string ProductNo = SW.SWGet_NameThree("ProductNo", "Tbl_ProductDetailsHd", "ProductNo", TxtPrdNo.Text, "CustomerCode", TxtCustCode.Text, "ExportDomestic", Cmbexport.Text);
                if (!string.IsNullOrEmpty(ProductNo))
                {
                    MessageBox.Show("Part No already exist for this customer", SW.strCompanyName);
                    return;
                }
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("VehicleModel", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Sno", typeof(int)));

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CustNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));          
            DtData.Columns.Add(new DataColumn("CustPoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AssessableValue", typeof(string)));            
            DtData.Columns.Add(new DataColumn("EDPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("EDAmt", typeof(string)));   
            DtData.Columns.Add(new DataColumn("VATPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("VATAmt", typeof(string)));
            DtData.Columns.Add(new DataColumn("CSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("CSTAmt", typeof(string)));
            DtData.Columns.Add(new DataColumn("ServiceTaxPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("ServiceTaxAmt", typeof(string)));
            DtData.Columns.Add(new DataColumn("SBCessPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("SBCessAmt", typeof(string)));
            DtData.Columns.Add(new DataColumn("Packing", typeof(string)));
            DtData.Columns.Add(new DataColumn("Onward", typeof(string)));
            DtData.Columns.Add(new DataColumn("Trolly", typeof(string)));
            DtData.Columns.Add(new DataColumn("ForDestAfterTax", typeof(string)));
            DtData.Columns.Add(new DataColumn("ForDestBeforeTax", typeof(string)));
            DtData.Columns.Add(new DataColumn("EffectiveFrom", typeof(string)));
            DtData.Columns.Add(new DataColumn("Sno", typeof(int)));

            for (int i = 0; i < GrdTax.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["CustNo"] = Convert.ToString(GrdTax.Rows[i].Cells[0].Value);
                DRow["WoNo"] = Convert.ToString(GrdTax.Rows[i].Cells[2].Value);
                DRow["CustPoNo"] = Convert.ToString(GrdTax.Rows[i].Cells[4].Value);
                DRow["Rate"] = Convert.ToString(GrdTax.Rows[i].Cells[5].Value);
                DRow["AssessableValue"] = Convert.ToString(GrdTax.Rows[i].Cells[6].Value);
                DRow["EDPer"] = Convert.ToString(GrdTax.Rows[i].Cells[7].Value);
                DRow["EDAmt"] = Convert.ToString(GrdTax.Rows[i].Cells[8].Value);
                DRow["VATPer"] = Convert.ToString(GrdTax.Rows[i].Cells[9].Value);
                DRow["VATAmt"] = Convert.ToString(GrdTax.Rows[i].Cells[10].Value);
                DRow["CSTPer"] = Convert.ToString(GrdTax.Rows[i].Cells[11].Value);
                DRow["CSTAmt"] = Convert.ToString(GrdTax.Rows[i].Cells[12].Value);
                DRow["ServiceTaxPer"] = Convert.ToString(GrdTax.Rows[i].Cells[13].Value);
                DRow["ServiceTaxAmt"] = Convert.ToString(GrdTax.Rows[i].Cells[14].Value);
                DRow["SBCessPer"] = Convert.ToString(GrdTax.Rows[i].Cells[15].Value);
                DRow["SBCessAmt"] = Convert.ToString(GrdTax.Rows[i].Cells[16].Value);
                DRow["Packing"] = Convert.ToString(GrdTax.Rows[i].Cells[17].Value);
                DRow["Onward"] = Convert.ToString(GrdTax.Rows[i].Cells[18].Value);
                DRow["Trolly"] = Convert.ToString(GrdTax.Rows[i].Cells[19].Value);
                DRow["ForDestAfterTax"] = Convert.ToString(GrdTax.Rows[i].Cells[20].Value);
                DRow["ForDestBeforeTax"] = Convert.ToString(GrdTax.Rows[i].Cells[21].Value);
                DRow["EffectiveFrom"] = Convert.ToString(GrdTax.Rows[i].Cells[22].Value);
                DRow["Sno"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }

            for (int i = 0; i < GrdProductVM.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["VehicleModel"] = Convert.ToString(GrdProductVM.Rows[i].Cells[0].Value);
                DRow1["Sno"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DtInsert = BL.InsertProduct(FlagType, DtAllocate, DtAllocate1, TxtPrdNo.Text, TxtPrdName.Text, TxtCustCode.Text, TxtCustName.Text, TxtFinishWeight.Text,
                TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyName.Text, CmbBOFSub.Text, Cmbexport.Text,
                CmbOE.Text, MdlAuto.StrUserName, 0, 0);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                GrdProductVM.Rows.Clear();
                GrdTax.Rows.Clear();
                BtnSubmit.Text = "&Submit";
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "Product Price");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                Location = "";
                CmbBOFSub.SelectedIndex = -1;
                Cmbexport.SelectedIndex = -1;
                CmbOE.SelectedIndex = -1;
                TxtPrdNo.Enabled = true;

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void GrdEditGroup_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value) != "")
            {
                if (GrdEditGroup.CurrentCell.ColumnIndex == 8)
                {
                    SW.SetFunctionalrights("Costing", "Product Price");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DisplayHD(Convert.ToString(GrdEditGroup.CurrentRow.Cells["ProductNo"].Value), Convert.ToString(GrdEditGroup.CurrentRow.Cells["CustomerCode"].Value), Convert.ToString(GrdEditGroup.CurrentRow.Cells["ExportDomestic"].Value));
                    DisplayDt1(Convert.ToString(GrdEditGroup.CurrentRow.Cells["ProductNo"].Value), Convert.ToString(GrdEditGroup.CurrentRow.Cells["CustomerCode"].Value), Convert.ToString(GrdEditGroup.CurrentRow.Cells["ExportDomestic"].Value));

                    TblCtrlPrdFamilyMaster.SelectedTab = Add;
                    // SW.SWFormButtonStatus(this, "Update");
                    TxtPrdNo.Enabled = false;
                    SW.SWFormButtonStatus(this, "Update");
                }
                else if (GrdEditGroup.CurrentCell.ColumnIndex == 9)
                {
                    SW.SetFunctionalrights("Costing", "Product Price");
                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete not allow", CompanyName);
                        return;
                    }
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String StrDeleteErrorResult;
                        DataTable DTFill = new DataTable();
                        DataTable DTFill1 = new DataTable();
                        DTFill = BL.InsertProduct("D", DTFill, DTFill1, Convert.ToString(GrdEditGroup.CurrentRow.Cells["ProductNo"].Value), TxtPrdName.Text, Convert.ToString(GrdEditGroup.CurrentRow.Cells["CustomerCode"].Value), TxtCustName.Text, TxtFinishWeight.Text,
                            TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyName.Text, CmbBOFSub.Text, Convert.ToString(GrdEditGroup.CurrentRow.Cells["ExportDomestic"].Value),
                            CmbOE.Text, MdlAuto.StrUserName, 0, 0);
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DTFill);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show(DTFill.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            FillGrid();
                        }
                        else
                        {
                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                        }
                    }
                }
            }
        }

        private void DisplayHD(string ProductNo, string CustCode, string ExportDomestic)
        {
            DataTable DTFill = new DataTable();
            DataTable DTFill1 = new DataTable();
            DataTable DtFamilyName = new DataTable();
            DTFill = BL.InsertProduct("S1", DTFill, DTFill1, ProductNo, TxtPrdName.Text, CustCode, TxtCustName.Text, TxtFinishWeight.Text,
                TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyName.Text, CmbBOFSub.Text, ExportDomestic,
                CmbOE.Text, MdlAuto.StrUserName, 0, 0);
            GrdTax.Rows.Clear();
            if (DTFill.Rows.Count > 0)
            {
                TxtPrdNo.Text = ProductNo;
                TxtPrdName.Text = DTFill.Rows[0]["ProductName"].ToString();
                TxtCustCode.Text = CustCode;
                TxtCustName.Text = DTFill.Rows[0]["CustomerGroupName"].ToString();
                TxtFinishWeight.Text = DTFill.Rows[0]["FinishedWgt"].ToString();
                TxtUomCode.Text = DTFill.Rows[0]["Uom"].ToString();
                TxtUomName.Text = SW.SWGet_Name("UOMName", "Tbl_uom", "UOmCode", TxtUomCode.Text);
                TxtPhost.Text = DTFill.Rows[0]["PhosphatedArea"].ToString();
                TxtPaint.Text = DTFill.Rows[0]["PaintedArea"].ToString();
               // txtPrdFamilyCode.Text = DTFill.Rows[0]["PrdFamilyName"].ToString();
                DataTable DTFill2 = new DataTable();
                DataTable DTFill3 = new DataTable();
               // DtFamilyName = BL.InsertProduct("ProductFamily", DTFill2, DTFill3, ProductNo, TxtPrdName.Text, CustCode, TxtCustName.Text, TxtFinishWeight.Text,
               // TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyCode.Text, CmbBOFSub.Text, ExportDomestic,
               // CmbOE.Text, MdlAuto.StrUserName, 0, 0);
                txtPrdFamilyName.Text = DTFill.Rows[0]["PrdFamilyName"].ToString();
                CmbBOFSub.Text = DTFill.Rows[0]["BOFsubcon"].ToString();
                Cmbexport.Text = ExportDomestic;
                CmbOE.Text = DTFill.Rows[0]["OESpare"].ToString();

                for (int i = 0; i < DTFill.Rows.Count; i++)
                {
                    GrdTax.Rows.Add();
                    GrdTax.Rows[i].Cells[0].Value = DTFill.Rows[i]["GrdCustomerCode"].ToString();
                    //Location = DTFill.Rows[i]["Location"].ToString();

                    GrdTax.Rows[i].Cells[1].Value = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DTFill.Rows[i]["GrdCustomerCode"].ToString());

                    GrdTax.Rows[i].Cells[2].Value = DTFill.Rows[i]["WoNo"].ToString();
                    GrdTax.Rows[i].Cells[3].Value = Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", DTFill.Rows[i]["WoNo"].ToString())).ToString("dd/MM/yyyy");
                    GrdTax.Rows[i].Cells[4].Value = DTFill.Rows[i]["CustPoNo"].ToString();

                    GrdTax.Rows[i].Cells[5].Value = DTFill.Rows[i]["Rate"].ToString();
                    GrdTax.Rows[i].Cells[6].Value = DTFill.Rows[i]["AssessableValue"].ToString();
                    GrdTax.Rows[i].Cells[7].Value = DTFill.Rows[i]["EDPer"].ToString();
                    GrdTax.Rows[i].Cells[8].Value = DTFill.Rows[i]["EDAmt"].ToString();
                    GrdTax.Rows[i].Cells[9].Value = DTFill.Rows[i]["VATPer"].ToString();
                    GrdTax.Rows[i].Cells[10].Value = DTFill.Rows[i]["VATAmt"].ToString();
                    GrdTax.Rows[i].Cells[11].Value = DTFill.Rows[i]["CSTPer"].ToString();
                    GrdTax.Rows[i].Cells[12].Value = DTFill.Rows[i]["CSTAmt"].ToString();
                    GrdTax.Rows[i].Cells[13].Value = DTFill.Rows[i]["ServiceTaxPer"].ToString();
                    GrdTax.Rows[i].Cells[14].Value = DTFill.Rows[i]["ServiceTaxAmt"].ToString();
                    GrdTax.Rows[i].Cells[15].Value = DTFill.Rows[i]["SBCessPer"].ToString();
                    GrdTax.Rows[i].Cells[16].Value = DTFill.Rows[i]["SBCessAmt"].ToString();
                    GrdTax.Rows[i].Cells[17].Value = DTFill.Rows[i]["Packing"].ToString();
                    GrdTax.Rows[i].Cells[18].Value = DTFill.Rows[i]["Onward"].ToString();
                    GrdTax.Rows[i].Cells[19].Value = DTFill.Rows[i]["Trolly"].ToString();
                    GrdTax.Rows[i].Cells[20].Value = DTFill.Rows[i]["ForDestAfterTax"].ToString();
                    GrdTax.Rows[i].Cells[21].Value = DTFill.Rows[i]["ForDestBeforeTax"].ToString();
                    GrdTax.Rows[i].Cells[22].Value = Convert.ToDateTime(DTFill.Rows[i]["EffectiveFrom"]).ToString("dd/MM/yyyy");
                    
                }
            }
        }

        private void DisplayDt1(string ProductNo, string CustCode, string ExportDomestic)
        {
            DataTable DTFill = new DataTable();
            DataTable DTFill1 = new DataTable();
            DTFill = BL.InsertProduct("Vs", DTFill, DTFill1, ProductNo, TxtPrdName.Text, CustCode, TxtCustName.Text, TxtFinishWeight.Text,
                TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyName.Text, CmbBOFSub.Text, ExportDomestic,
                CmbOE.Text, MdlAuto.StrUserName, 0, 0);
            GrdProductVM.Rows.Clear();
            if (DTFill.Rows.Count > 0)
            {
                for (int i = 0; i < DTFill.Rows.Count; i++)
                {
                    GrdProductVM.Rows.Add();
                    GrdProductVM.Rows[i].Cells[0].Value = DTFill.Rows[i]["VehicleModel"].ToString();
                }
            }
        }

        private void TblCtrlPrdFamilyMaster_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblCtrlPrdFamilyMaster.SelectedTab.Text == "Edit")
            {
                FillGrid();
            }
        }

        private void FillGrid()
        {
            DataTable DTFill = new DataTable();
            DataTable DTFill1 = new DataTable();
            DTFill = BL.InsertProduct("all", DTFill, DTFill1, TxtPrdNo.Text, TxtPrdName.Text, TxtCustCode.Text, TxtCustName.Text, TxtFinishWeight.Text,
                TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyName.Text, CmbBOFSub.Text, Cmbexport.Text,
                CmbOE.Text, MdlAuto.StrUserName, 0, 0);
            GrdEditGroup.AutoGenerateColumns = false;
            GrdEditGroup.DataSource = DTFill;
            SW.SWRowHeaderNo(GrdEditGroup);
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Costing", "Product Price");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);

                GrdProductVM.Rows.Clear();
                GrdTax.Rows.Clear();
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                Location = "";
                CmbBOFSub.SelectedIndex = -1;
                Cmbexport.SelectedIndex = -1;
                CmbOE.SelectedIndex = -1;
                TxtPrdNo.Enabled = true;
                //if (gridUpload.Rows.Count > 1)
                //{
                //    gridUpload.DataSource = null;
                //}
                //else
                //{
                //    gridUpload.Rows.Clear();
                //}
            }
        }

        private void GrdTax_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdTax);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            txtEGroup.Clear();
            FillGrid();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            DataTable DTFill = new DataTable();
            DataTable DTFill1 = new DataTable();
            DTFill = BL.InsertProduct("SS", DTFill, DTFill1, txtEGroup.Text, TxtPrdName.Text, TxtCustCode.Text, TxtCustName.Text, TxtFinishWeight.Text,
                TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyName.Text, CmbBOFSub.Text, Cmbexport.Text,
                CmbOE.Text, MdlAuto.StrUserName, 0, 0);
            GrdEditGroup.AutoGenerateColumns = false;
            GrdEditGroup.DataSource = DTFill;
            SW.SWRowHeaderNo(GrdEditGroup);
        }

        //private void BtnDtBrowse_Click(object sender, EventArgs e)
        //{
        //    try
        //    {

        //        DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
        //        if (result == DialogResult.OK) // Test result.
        //        {
        //            string file = openFileDialog1.FileName;

        //            String filename = DialogResult.ToString();
        //            var excelApp = new Excel.Application();
        //            excelApp.Visible = true;
        //            txtfileuploadDt.Text = file;
        //            excelApp.Workbooks.Open(txtfileuploadDt.Text);
        //        }
        //    }

        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void BtnDtupload_Click(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (txtfileuploadDt.Text != "")
        //        {
        //            string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
        //            if (Ext == ".xls" || Ext == ".xlsx")
        //            {
        //                string FilePath = txtfileuploadDt.Text;
        //                FileCopy1();
        //                FillGridFromExcelSheet(FilePath, Ext, "yes");
        //                // progressBar1.Visible = true;
        //            }
        //            else
        //            {
        //                MessageBox.Show("Please upload valid Excel File");
        //                gridUpload.DataSource = null;

        //            }
        //        }
        //        else
        //        {
        //            MessageBox.Show("Please Browse the file");
        //            return;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void FileCopy1()
        //{
        //    try
        //    {

        //        string sp = txtfileuploadDt.Text;
        //        string[] sps;
        //        string UplodeFile = "";
        //        sps = sp.Split(".".ToCharArray());
        //        string fileName = "ProductDetails";
        //        string sourcePath = txtfileuploadDt.Text;
        //        string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\Upload Documents";
        //        string sourceFile = System.IO.Path.Combine(sourcePath);
        //        UplodeFile = System.IO.Path.Combine(sourcePath);
        //        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

        //        if (!System.IO.Directory.Exists(targetPath))
        //        {
        //            System.IO.Directory.CreateDirectory(targetPath);
        //        }
        //        UplodeFile = destFile;
        //        string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\Upload Documents\\" + fileName + "." + sps.Last();
        //        string File = System.IO.Path.GetFileName(ExsitFile);

        //        if (File == fileName + "." + sps.Last())
        //        {
        //            try
        //            {
        //                System.IO.File.Delete(ExsitFile);
        //            }
        //            catch (System.IO.IOException iox)
        //            {
        //                Console.WriteLine(iox.Message);
        //            }
        //        }
        //        System.IO.File.Copy(sourceFile, destFile, true);
        //    }
        //    catch (System.IO.IOException e)
        //    {
        //        Console.WriteLine(e.Message);
        //        return;
        //    }
        //}

        //private void FillGridFromExcelSheet(string FilePath, string ext, string isHader)
        //{
        //    gridUpload.Visible = true;
        //    SW.SWGridColor(gridUpload);

        //    gridUpload.DataSource = null;
        //    //  gridUpload.DataBind();
        //    string connectionString = "";
        //    if (ext == ".xls")
        //    {   //For Excel 97-03
        //        connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR=Yes;IMEX=1;'";
        //    }
        //    else if (ext == ".xlsx")
        //    {    //For Excel 07 and greater
        //        connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1};IMEX=1;'";
        //    }
        //    connectionString = String.Format(connectionString, FilePath, isHader);
        //    OleDbConnection conn = new OleDbConnection(connectionString);
        //    OleDbCommand cmd = new OleDbCommand();
        //    OleDbDataAdapter dataAdapter = new OleDbDataAdapter();
        //    DataTable dt = new DataTable();
        //    cmd.Connection = conn;
        //    //Fetch 1st Sheet Name
        //    conn.Open();
        //    DataTable dtSchema;
        //    dtSchema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
        //    string ExcelSheetName = dtSchema.Rows[0]["TABLE_NAME"].ToString();
        //    conn.Close();
        //    //Read all data of fetched Sheet to a Data Table
        //    conn.Open();
        //    cmd.CommandText = "SELECT * From [" + ExcelSheetName + "]";
        //    dataAdapter.SelectCommand = cmd;
        //    dataAdapter.Fill(dt);
        //    conn.Close();
        //    //Bind Sheet Data to GridView
        //    //gvImportdata.Caption = Path.GetFileName(FilePath);
        //    gridUpload.DataSource = dt;

        //}

        //private void SaveData()
        //{


        //    DataTable DtInsert = new DataTable();
        //    DataTable DtData = new DataTable();
        //    DataTable DtAllocate = new DataTable();
        //    DataRow DRow = null;

        //    DtData.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("ProductNo", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("Location", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("BasicPrice", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("AssessableValue", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("EDPer", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("EDAmt", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("CESSPer", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("CESSAmt", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("SHCessPer", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("SHCessPerAmt", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("VATPer", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("VATAmt", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("CSTPer", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("CSTAmt", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("Packing", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("Onward", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("Trolly", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("ForDestAfterTax", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("ForDestBeforeTax", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("EffectiveFrom", typeof(string)));
        //    DtData.Columns.Add(new DataColumn("Sno", typeof(int)));

        //    for (int i = 0; i < gridUpload.RowCount - 1; i++)
        //    {
        //        DRow = DtData.NewRow();

        //        DRow["CustomerCode"] = Convert.ToString(gridUpload.Rows[i].Cells[0].Value);
        //        DRow["ProductNo"] = Convert.ToString(gridUpload.Rows[i].Cells[2].Value);
        //        DRow["Location"] = Convert.ToString(gridUpload.Rows[i].Cells[3].Value);
        //        DRow["BasicPrice"] = Convert.ToString(gridUpload.Rows[i].Cells[4].Value);
        //        DRow["AssessableValue"] = Convert.ToString(gridUpload.Rows[i].Cells[4].Value);
        //        DRow["EDPer"] = Convert.ToString(gridUpload.Rows[i].Cells[6].Value);
        //        DRow["EDAmt"] = Convert.ToString(gridUpload.Rows[i].Cells[8].Value);
        //        DRow["CESSPer"] = Convert.ToString(gridUpload.Rows[i].Cells[10].Value);
        //        DRow["CESSAmt"] = Convert.ToString(gridUpload.Rows[i].Cells[11].Value);
        //        DRow["SHCessPer"] = Convert.ToString(gridUpload.Rows[i].Cells[13].Value);
        //        DRow["SHCessPerAmt"] = Convert.ToString(gridUpload.Rows[i].Cells[14].Value);
        //        DRow["VATPer"] = Convert.ToString(gridUpload.Rows[i].Cells[16].Value);
        //        DRow["VATAmt"] = Convert.ToString(gridUpload.Rows[i].Cells[17].Value);
        //        DRow["CSTPer"] = Convert.ToString(gridUpload.Rows[i].Cells[19].Value);
        //        DRow["CSTAmt"] = Convert.ToString(gridUpload.Rows[i].Cells[20].Value);
        //        DRow["Packing"] = Convert.ToString(gridUpload.Rows[i].Cells[21].Value);
        //        DRow["Onward"] = Convert.ToString(gridUpload.Rows[i].Cells[22].Value);
        //        DRow["Trolly"] = Convert.ToString(gridUpload.Rows[i].Cells[24].Value);
        //        DRow["ForDestAfterTax"] = Convert.ToString(gridUpload.Rows[i].Cells[25].Value);
        //        DRow["ForDestBeforeTax"] = Convert.ToString(gridUpload.Rows[i].Cells[26].Value);
        //        DRow["EffectiveFrom"] = Convert.ToString(gridUpload.Rows[i].Cells[27].Value);
        //        DRow["Sno"] = Convert.ToInt32(i + 1);
        //        DtData.Rows.Add(DRow);
        //        DtAllocate = DtData;

        //    }
        //    if (DtAllocate.Rows.Count > 0)
        //    {
        //        DataTable Dtbank = new DataTable();
        //        Dtbank = BL.UploadProduct("UploadDt", DtAllocate, MdlAuto.StrUserName);
        //        ErrorResult = BL.checkErrorinDatatable(Dtbank);
        //        if (ErrorResult == "No Error" || ErrorResult == "No Records")
        //        {
        //            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            gridUpload.DataSource = null;
        //            SW.SWCntrlsClear(this);
        //            StrAction = "Save";
        //            gridUpload.Visible = false;
        //            txtfileuploadDt.Clear();
        //            BtnSubmit.Text = "&Submit";
        //            // SW.SWFormButtonStatus(this, "Save");

        //        }
        //        else
        //        {
        //            MessageBox.Show("Error Result :" + ErrorResult.ToString());
        //        }

        //    }
        //}

        //private void button5_Click(object sender, EventArgs e)
        //{
        //    SaveData();
        //}

        //private void gridUpload_RowsAdded(object sender, System.Windows.Forms.DataGridViewRowsAddedEventArgs e)
        //{
        //    SW.SWRowHeaderNo(gridUpload);
        //}

        //private void gridUpload_RowsRemoved(object sender, System.Windows.Forms.DataGridViewRowsRemovedEventArgs e)
        //{
        //    SW.SWRowHeaderNo(gridUpload);
        //}

        private void BtnDtdownload_Click(object sender, EventArgs e)
        {


            SaveFileDialog sfd = new SaveFileDialog();
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                String Path = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\ProductDetails.xlsx";
                string Extension = System.IO.Path.GetExtension(Path);
                System.IO.File.Copy(Path, sfd.FileName + Extension, true);
                MessageBox.Show("File Downloaded Successfully", SW.strCompanyName);

            }
        }

        private void ProductPrice_FormClosed(object sender, System.Windows.Forms.FormClosedEventArgs e)
        {
            //try
            //{
            //    e.Cancel = true;
            //    SW.SWCallSave(this, "EXIT");
            //    SW.SWFormButtonStatus(this, "Exit");
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void ProductPrice_FormClosing(object sender, System.Windows.Forms.FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Costing", "Product Price");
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

        private void GrdProductVM_RowsAdded(object sender, System.Windows.Forms.DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProductVM);
        }

        private void GrdProductVM_RowsRemoved(object sender, System.Windows.Forms.DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProductVM);
        }

        private void txtEGroup_DoubleClick(object sender, EventArgs e)
        {
            if (GrdEditGroup.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("ProductNoEdit");
                FrmView FrmV = new FrmView(this, "ProductPrice");
                FrmV.Show(this);
            }
        }

        private void GrdEditGroup_RowsAdded(object sender, System.Windows.Forms.DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdEditGroup);
        }

        private void calculateTotal()
        {
            if (GrdTax.Rows.Count > 0)
            {
                double Amount = 0;
                double a = 0;
                double b = 0;


                for (int i = 0; i < GrdTax.Rows.Count - 1; i++)
                {

                    b = Convert.ToDouble(GrdTax.Rows[i].Cells[1].Value);
                    a = Convert.ToDouble(GrdTax.Rows[i].Cells[2].Value);

                    a = b;
                    a = Convert.ToDouble(b);
                    GrdTax.Rows[i].Cells[2].Value = a;

                    if (Convert.ToString(GrdTax.Rows[i].Cells[1].Value) == "" || Convert.ToString(GrdTax.Rows[i].Cells[1].Value) == "null")
                    {
                        GrdTax.Rows[i].Cells[1].Value = "0.00";
                    }
                    if (Convert.ToString(GrdTax.Rows[i].Cells[3].Value) == "" || Convert.ToString(GrdTax.Rows[i].Cells[3].Value) == "null")
                    {
                        GrdTax.Rows[i].Cells[3].Value = "0.00";
                    }
                    if (Convert.ToString(GrdTax.Rows[i].Cells[4].Value) == "" || Convert.ToString(GrdTax.Rows[i].Cells[4].Value) == "null")
                    {
                        GrdTax.Rows[i].Cells[4].Value = "0.00";
                    }
                    if (Convert.ToString(GrdTax.Rows[i].Cells[5].Value) == "" || Convert.ToString(GrdTax.Rows[i].Cells[5].Value) == "null")
                    {
                        GrdTax.Rows[i].Cells[5].Value = "0.00";
                    }
                    if (Convert.ToString(GrdTax.Rows[i].Cells[19].Value) == "" || Convert.ToString(GrdTax.Rows[i].Cells[19].Value) == "null")
                    {
                        GrdTax.Rows[i].Cells[19].Value = "0.00";
                    }
                    GrdTax.Rows[i].Cells[19].Value = Convert.ToString(Convert.ToDouble(GrdTax.Rows[i].Cells[1].Value) + Convert.ToDouble(GrdTax.Rows[i].Cells[3].Value) + Convert.ToDouble(GrdTax.Rows[i].Cells[4].Value) + Convert.ToDouble(GrdTax.Rows[i].Cells[5].Value));
                    Amount = Amount + Convert.ToDouble(GrdTax.Rows[i].Cells[19].Value);
                }
                //int k = GrdCustSupplies.Rows.Count - 1;
                //Suppqty = Suppqty / k;
                //txtCost.Text = Convert.ToString(Amount);
            }

        }

        private void GrdTax_CellEnter(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {

        }

        private void GrdTax_CellLeave(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {

        }

        private void GrdTax_CellContentClick(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {

        }

        private void label11_Click(object sender, EventArgs e)
        {

        }

        private void GrdTax_CellEnter_1(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {
            //calculateTotal();
        }

        private void GrdTax_CellLeave_1(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {
          //  calculateTotal();
        }

        private void txtEGroup_KeyDown(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductNoEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtEGroup_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProductNoEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;

        }

        private void txtGrpCodeSrch_KeyDown(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductNoRpt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtGrpCodeSrch_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProductNoRpt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        //private void BtnExport_Click(object sender, EventArgs e)
        //{
        //    SaveFileDialog sfd = new SaveFileDialog();
        //    sfd.Filter = "Excel (*.xls)|*.xls";
        //    if (sfd.ShowDialog() == DialogResult.OK)
        //    {
        //        GrdRCustomer.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
        //        System.Diagnostics.Process.Start(sfd.FileName);
        //    }
        //}

        //private void BtnRefresh_Click(object sender, EventArgs e)
        //{
        //    txtGrpCodeSrch.Clear();
        //    GrdRCustomer.Rows.Count = 1;
        //}

        //private void BtnProcess_Click(object sender, EventArgs e)
        //{
        //    GrdRCustomer.Rows.Count = 1;
        //    DataTable dt = new DataTable();
        //    DataTable dtL1 = new DataTable();
        //    DataTable dtL2 = new DataTable();
        //    int j = 0;
        //    dt = BL.InsertProduct("ProductPriceRpt", dtL1, dtL2, txtGrpCodeSrch.Text, TxtPrdName.Text, TxtCustCode.Text, TxtCustName.Text, TxtFinishWeight.Text,
        //        TxtUomCode.Text, TxtPhost.Text, TxtPaint.Text, txtPrdFamilyCode.Text, CmbBOFSub.Text, Cmbexport.Text,
        //        CmbOE.Text, MdlAuto.StrUserName, 0, 0);
        //    if (dt.Rows.Count > 0)
        //    {
        //        for (int i = 1; i <= dt.Rows.Count; i++)
        //        {
        //            GrdRCustomer.Rows.Add();
        //            GrdRCustomer[i, 1] = dt.Rows[i - 1]["ProductNo"].ToString();
        //            GrdRCustomer[i, 2] = dt.Rows[i - 1]["ProductName"].ToString();
        //            GrdRCustomer[i, 3] = dt.Rows[i - 1]["CustomerCode"].ToString();
        //            GrdRCustomer[i, 4] = dt.Rows[i - 1]["CustomerName"].ToString();
        //            GrdRCustomer[i, 5] = dt.Rows[i - 1]["Uom"].ToString();
        //            GrdRCustomer[i, 6] = dt.Rows[i - 1]["PrdFamilyName"].ToString();
        //            GrdRCustomer[i, 7] = dt.Rows[i - 1]["FinishedWgt"].ToString();
        //            GrdRCustomer[i, 8] = dt.Rows[i - 1]["PhosphatedArea"].ToString();
        //            GrdRCustomer[i, 9] = dt.Rows[i - 1]["PaintedArea"].ToString();
        //            GrdRCustomer[i, 10] = dt.Rows[i - 1]["BOFSubCon"].ToString();
        //            GrdRCustomer[i, 11] = dt.Rows[i - 1]["ExportDomestic"].ToString();
        //            GrdRCustomer[i, 12] = dt.Rows[i - 1]["OESpare"].ToString();
        //            GrdRCustomer[i, 13] = dt.Rows[i - 1]["Location"].ToString();
        //            GrdRCustomer[i, 14] = dt.Rows[i - 1]["BasicPrice"].ToString();
        //            GrdRCustomer[i, 15] = dt.Rows[i - 1]["AssessableValue"].ToString();
        //            GrdRCustomer[i, 16] = dt.Rows[i - 1]["Packing"].ToString();
        //            GrdRCustomer[i, 17] = dt.Rows[i - 1]["Onward"].ToString();
        //            GrdRCustomer[i, 18] = dt.Rows[i - 1]["ForDestAfterTax"].ToString();
        //            GrdRCustomer[i, 19] = dt.Rows[i - 1]["ForDestBeforeTax"].ToString();
        //            GrdRCustomer[i, 20] = dt.Rows[i - 1]["EffectiveFrom"].ToString();
        //            j++;
        //        }
        //        SW.SWRowHeaderNocomp(GrdRCustomer);
        //    }
        //}

        private void txtGrpCodeSrch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductNoRpt");
            FrmView FrmV = new FrmView(this, "ProductPrice");
            FrmV.Show(this);
        }

        //private void txtGrpCodeSrch_Enter(object sender, EventArgs e)
        //{
        //    Help.Visible = true;
        //}

        //private void txtGrpCodeSrch_Leave(object sender, EventArgs e)
        //{
        //    Help.Visible = false;
        //}

        private void TxtPrdNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemDetails");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
            FrmV.ShowDialog(this);
        }

        private void TxtPrdNo_Enter(object sender, EventArgs e)
        {
            label23.Visible = true;
        }

        private void TxtPrdNo_KeyDown(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ItemDetails");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtPrdNo_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemDetails");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtPrdNo_Leave(object sender, EventArgs e)
        {
            label23.Visible = false;
        }

        private void ProductPrice_HelpRequested(object sender, System.Windows.Forms.HelpEventArgs hlpevent)
        {

        }

        private void txtPrdFamilyName_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("ProductFamily");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
            FrmV.ShowDialog(this);
        }

        private void txtPrdFamilyName_KeyDown_1(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductFamily");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtPrdFamilyName_KeyPress_1(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProductFamily");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductPrice");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdTax.Rows.Clear();
            DataTable Dt = new DataTable();
            Dt = BL.SelectProductDetails("BtnProcess", TxtPrdNo.Text, TxtCustCode.Text);
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GrdTax.Rows.Add();
                    GrdTax.Rows[i].Cells[0].Value = Dt.Rows[i]["CustomerCode"].ToString();
                    GrdTax.Rows[i].Cells[1].Value = Dt.Rows[i]["CustomerName"].ToString();
                    GrdTax.Rows[i].Cells[2].Value = Dt.Rows[i]["Wono"].ToString();
                    GrdTax.Rows[i].Cells[3].Value = Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", Dt.Rows[i]["WoNo"].ToString())).ToString("dd/MM/yyyy");
                    GrdTax.Rows[i].Cells[4].Value = Dt.Rows[i]["CustPono"].ToString();
                    GrdTax.Rows[i].Cells[5].Value = Dt.Rows[i]["Rate"].ToString();
                    GrdTax.Rows[i].Cells[6].Value = Dt.Rows[i]["AsseValue"].ToString();
                    GrdTax.Rows[i].Cells[7].Value = Dt.Rows[i]["ExciseDutyPer"].ToString();
                    GrdTax.Rows[i].Cells[8].Value = Dt.Rows[i]["ExciseDutyAmt"].ToString();
                    GrdTax.Rows[i].Cells[9].Value = Dt.Rows[i]["VatPer"].ToString();
                    GrdTax.Rows[i].Cells[10].Value = Dt.Rows[i]["VatAmt"].ToString(); 
                    GrdTax.Rows[i].Cells[11].Value = Dt.Rows[i]["CSTPer"].ToString();
                    GrdTax.Rows[i].Cells[12].Value = Dt.Rows[i]["CSTAmt"].ToString();
                    GrdTax.Rows[i].Cells[13].Value = Dt.Rows[i]["ServiceTaxPer"].ToString();
                    GrdTax.Rows[i].Cells[14].Value = Dt.Rows[i]["ServiceTaxAmt"].ToString();
                    GrdTax.Rows[i].Cells[15].Value = Dt.Rows[i]["SBCessPer"].ToString();
                    GrdTax.Rows[i].Cells[16].Value = Dt.Rows[i]["SBCessAmt"].ToString();
                    GrdTax.Rows[i].Cells[17].Value = Dt.Rows[i]["PackingForward"].ToString();
                    GrdTax.Rows[i].Cells[18].Value = Dt.Rows[i]["Onward"].ToString();
                    GrdTax.Rows[i].Cells[19].Value = Dt.Rows[i]["Trolly"].ToString();
                    GrdTax.Rows[i].Cells[20].Value = Dt.Rows[i]["ForDestAfterTax"].ToString();
                    GrdTax.Rows[i].Cells[21].Value = Dt.Rows[i]["ForDestBeforeTax"].ToString();
                    GrdTax.Rows[i].Cells[22].Value = Convert.ToDateTime(Dt.Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                }
            }
        }
    }
}