using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class Competitor_Price_Details : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        public Competitor_Price_Details()
        {
            InitializeComponent();

        }

        private void Competitor_Price_Details_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Costing", "Competitor Price Details");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FillGrid();
            SW.SWGridColor(GrdType);
            SW.SWGridColor(MRPCost);
            SW.SWGridColor(GrdLocation);
           
        }

        private void Add_Click(object sender, EventArgs e)
        {
        }

        private void dataGridViewEx1_CellContentClick(object sender, DataGridViewCellEventArgs e)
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
                if (txtTaxcode.Text == "")
                {
                    MessageBox.Show("Product No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtTaxcode.Focus();
                    return;
                }
                else if (TxtUOM.Text == "")
                {
                    MessageBox.Show("Uom should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtUOM.Focus();
                    return;
                }
                else
                {

                    if (SW.ValidateForm(this))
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
                insertCompetitorPriceHt(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                insertCompetitorPriceHt(StrFlagtype);
            }
        }

        private void insertCompetitorPriceHt(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Sno", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProductNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CompetitorName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Basic", typeof(string)));
            DtData.Columns.Add(new DataColumn("Packing", typeof(string)));
            DtData.Columns.Add(new DataColumn("Fright", typeof(string)));
            DtData.Columns.Add(new DataColumn("BeforeMODVAT", typeof(string)));

            for (int i = 0; i < GrdLocation.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ProductNo"] = txtTaxcode.Text;
                DRow["CompetitorName"] = Convert.ToString(GrdLocation.Rows[i].Cells[0].Value);
                DRow["Basic"] = Convert.ToString(GrdLocation.Rows[i].Cells[1].Value);
                DRow["Packing"] = Convert.ToString(GrdLocation.Rows[i].Cells[2].Value);
                DRow["Fright"] = Convert.ToString(GrdLocation.Rows[i].Cells[3].Value);
                DRow["BeforeMODVAT"] = Convert.ToString(GrdLocation.Rows[i].Cells[4].Value);
                DRow["Sno"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                DtInsert = BL.insertCompetitorPriceHt("I", txtTaxcode.Text, txtTaxName.Text, TxtUOMCode.Text, "", "", DtAllocate, "", 1, 1);
            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.insertCompetitorPriceHt("U", txtTaxcode.Text, txtTaxName.Text, TxtUOMCode.Text, "", "", DtAllocate, "", 1, 1);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "Competitor Price Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdLocation.Rows.Clear();
                MRPCost.Rows.Clear();
                FillGrid();
                DtData.Rows.Clear();
                BtnSubmit.Enabled = true;
                TxtUOM.ReadOnly = false;
                BtnSubmit.Text = "&Submit";
            }
        }

        private void FillGrid()
        {
            DataTable dt = new DataTable();
            DataTable db = new DataTable();
            GrdType.Rows.Clear();
            dt = BL.insertCompetitorPriceHt("s", txtTaxcode.Text, txtTaxName.Text, "", "", "", db, "", 1, 11);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["ProductNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = dt.Rows[i]["ProductName"].ToString();
                    GrdType.Rows[i].Cells[2].Value = dt.Rows[i]["UOM"].ToString();
                    GrdType.Rows[i].Cells[3].Value = dt.Rows[i]["BeforeMODVAT"].ToString();

                }
                SW.SWRowHeaderNo(GrdType);
            }
        }

        private void FillProduct()
        {
            if (txtTaxcode.Text != "")
            {
                DataTable dt = new DataTable();
                DataTable db = new DataTable();
                MRPCost.Rows.Clear();
                dt = BL.insertCompetitorPriceHt("T", txtTaxcode.Text, txtTaxName.Text, "", "", "", db, "", 1, 11);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        MRPCost.Rows.Add();
                        MRPCost.Rows[i].Cells[0].Value = dt.Rows[i]["CustomerCode"].ToString();
                        MRPCost.Rows[i].Cells[1].Value = dt.Rows[i]["CustomerName"].ToString();
                        MRPCost.Rows[i].Cells[2].Value = dt.Rows[i]["ExportDomestic"].ToString();
                        MRPCost.Rows[i].Cells[3].Value = dt.Rows[i]["Location"].ToString();
                        MRPCost.Rows[i].Cells[4].Value = dt.Rows[i]["ForDestBeforeTax"].ToString();
                        MRPCost.Rows[i].Cells[5].Value = Convert.ToDateTime(dt.Rows[i]["EffectiveFrom"]).ToString("dd/MM/yyyy");
                    }
                    SW.SWRowHeaderNo(MRPCost);
                }
            }
        }

        private void tbCntrlStax_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCntrlStax.SelectedTab.Text == "Edit")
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
                        SW.SetFunctionalrights("Costing", "Competitor Price Details");
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        BtnSubmit.Text = "&Submit";
                        GrdLocation.Rows.Clear();
                        MRPCost.Rows.Clear();
                        TxtUOM.ReadOnly = false;
                        //CodeGen();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSTranNo.Clear();
            FillGrid();

        }

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            GrdType.Rows.Clear();
            DataTable ds1 = new DataTable();
            DataTable Selectdt1 = new DataTable();
            ds1 = BL.insertCompetitorPriceHt("S2", TxtSTranNo.Text, "", "", "", "", Selectdt1, "", 1, 11);
            int row = ds1.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = ds1.Rows[i]["ProductNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = ds1.Rows[i]["ProductName"].ToString();
                    GrdType.Rows[i].Cells[2].Value = ds1.Rows[i]["UOM"].ToString();
                    GrdType.Rows[i].Cells[3].Value = ds1.Rows[i]["BeforeMODVAT"].ToString();
                }
                SW.SWRowHeaderNo(GrdType);
            }
        }

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup");
            FrmView FrmV = new FrmView(this, "CompPrice");
            FrmV.Show(this);
        }

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CompPrice");
                FrmV.Show(this);
                e.Handled = true;
            }

        }

        private void TxtSTranNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroup");
                FrmView FrmV = new FrmView(this, "CompPrice");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EditGroup":
                        SW.SWComSearch("select distinct a.ProductNo,a.ProductName  from  Tbl_CompetitorPriceHd a where 1=1 ", "EditGroup", "ProductNo", "ProductName", this, "where", "Product No", "Product Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Product":
                        SW.SWComSearch("Select Distinct Productno,productName from Tbl_ProductDetailsHd where Productno<>'' ", "Product", "ProductNo", "ProductName", this, "where", "Product No", "Product Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "RptCompPrice":
                        SW.SWComSearch("select distinct a.ProductNo,a.ProductName  from  Tbl_CompetitorPriceHd a where 1=1 ", "RptCompPrice", "ProductNo", "ProductName", this, "where", "Product No", "Product Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "UOM":
                        SW.SWComSearch("select distinct UomCode,UomName from tbl_uom", "UOM", "UomCode", "UomName", this, "", "UOM Code", "UOM Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtSTranNo.Text = FrmView.listvar;
                        break;

                    case "Product":
                        txtTaxcode.Text = FrmView.listvar;
                        txtTaxName.Text = FrmView.ListSubVar;
                        break;

                    //case "RptCompPrice":
                    //    txtGrpCodeSrch.Text = FrmView.listvar;
                    //    break;

                    case "UOM":
                        TxtUOMCode.Text = FrmView.listvar;
                        TxtUOM.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != null)
            {
                if (GrdType.CurrentCell.ColumnIndex == 4)
                {
                    SW.SetFunctionalrights("Costing", "Competitor Price Details");
                    //FrmCaliEntry_Activated("", e);
                    StrAction = "Update";
                    txtTaxcode.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                    txtTaxName.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                    TxtUOM.Text = SW.SWGet_Name("UomName", "tbl_uom", "UomCode", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                    TxtUOMCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[2].Value);
                    BtnSubmit.Text = "&Update";
                    
                    DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectDt");
                    tbCntrlStax.SelectedTab = Add;
                    TxtUOM.ReadOnly = true;
                    SW.SWFormButtonStatus(this, "Update");
                }
                else if (GrdType.CurrentCell.ColumnIndex == 5)
                {
                    SW.SetFunctionalrights("Costing", "Competitor Price Details");
                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete not allow", CompanyName);
                        return;
                    }
                    StrAction = "Delete";
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.insertCompetitorPriceHt("D", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "", "", DeleteDtData, "", 1, 11);
                        //    BL.Insertcustomersupplies("D", DtAllocate, Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "", 1, 1);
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

        public void DisplayDtTable(String group, String FlagType)
        {
            try
            {
                GrdLocation.Rows.Clear();
                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();
                ds = BL.insertCompetitorPriceHt("S1", group, "", "", "", "", Selectdt, "", 1, 11);
                // BL.Insertcustomersupplies("S2", Selectdt, group, "", "", "", "", "", "", "", "", 1, 1);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdLocation.Rows.Add();
                        GrdLocation.Rows[i].Cells[0].Value = ds.Rows[i]["CompetitorName"].ToString();
                        GrdLocation.Rows[i].Cells[1].Value = ds.Rows[i]["Basic"].ToString();
                        GrdLocation.Rows[i].Cells[2].Value = ds.Rows[i]["Packing"].ToString();
                        GrdLocation.Rows[i].Cells[3].Value = ds.Rows[i]["Fright"].ToString();
                        GrdLocation.Rows[i].Cells[4].Value = ds.Rows[i]["BeforeMODVAT"].ToString();

                    }
                    SW.SWRowHeaderNo(GrdLocation);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Costing", "Competitor Price Details");
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                GrdLocation.Rows.Clear();
                MRPCost.Rows.Clear();
                TxtUOM.ReadOnly = false;
                BtnSubmit.Text = "&Submit";
            }
        }

        private void txtTaxcode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Product");
                FrmView FrmV = new FrmView(this, "CompPrice");
                FrmV.Show(this);
            }
        }

        private void txtTaxcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CompPrice");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void txtTaxcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Product");
                    FrmView FrmV = new FrmView(this, "CompPrice");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void txtTaxcode_TextChanged(object sender, EventArgs e)
        {
            FillProduct();
        }

        private void txtGrpCodeSrch_Click(object sender, EventArgs e)
        {
            Callsearch("RptCompPrice");
            FrmView FrmV = new FrmView(this, "CompPrice");
            FrmV.Show(this);
        }

        private void txtGrpCodeSrch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RptCompPrice");
                FrmView FrmV = new FrmView(this, "CompPrice");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void txtGrpCodeSrch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RptCompPrice");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CompPrice");
                FrmV.Show(this);
                e.Handled = true;
            }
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
        //    dt = BL.insertCompetitorPriceHt("CompetitorPriceDetailsRpt", txtGrpCodeSrch.Text, txtTaxName.Text, TxtUOMCode.Text, "", "", dtL1, "", 1, 1);
        //    if (dt.Rows.Count > 0)
        //    {
        //        for (int i = 1; i <= dt.Rows.Count; i++)
        //        {
        //            GrdRCustomer.Rows.Add();
        //            GrdRCustomer[i, 1] = dt.Rows[i - 1]["ProductNo"].ToString();
        //            GrdRCustomer[i, 2] = dt.Rows[i - 1]["ProductName"].ToString();
        //            GrdRCustomer[i, 3] = dt.Rows[i - 1]["UomName"].ToString();
        //            GrdRCustomer[i, 4] = dt.Rows[i - 1]["CompetitorName"].ToString();
        //            GrdRCustomer[i, 5] = dt.Rows[i - 1]["Basic"].ToString();
        //            GrdRCustomer[i, 6] = dt.Rows[i - 1]["Packing"].ToString();
        //            GrdRCustomer[i, 7] = dt.Rows[i - 1]["Fright"].ToString();
        //            GrdRCustomer[i, 8] = dt.Rows[i - 1]["BeforeMODVAT"].ToString();
        //            j++;
        //        }
        //        SW.SWRowHeaderNocomp(GrdRCustomer);
        //    }
        //}

        //private void txtGrpCodeSrch_Enter(object sender, EventArgs e)
        //{
        //    Help.Visible = true;

        //}

        //private void txtGrpCodeSrch_Leave(object sender, EventArgs e)
        //{
        //    Help.Visible = false;
        //}

        private void TxtUOM_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("UOM");
                FrmView FrmV = new FrmView(this, "CompPrice");
                FrmV.Show(this);
            }
        }

        private void TxtUOM_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp.Visible = true;
            }
        }

        private void TxtUOM_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("UOM");
                    FrmView FrmV = new FrmView(this, "CompPrice");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void TxtUOM_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("UOM");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CompPrice");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtUOM_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp.Visible = false;
            }
        }

        private void Competitor_Price_Details_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Costing", "Competitor Price Details");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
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
