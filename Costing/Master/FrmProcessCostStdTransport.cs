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
    public partial class FrmProcessCostStdTransport : Form
    {
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult;

        DataTable Dt1 = new DataTable();
        DataTable Dt2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();

        DataRow DRow6 = null;
        public FrmProcessCostStdTransport()
        {
            InitializeComponent();
        }

        private void Process_Cost_Std_Transport_Load(object sender, EventArgs e)
        {
            SW.SWGridColor(GrdTransport);
            SW.SWRowHeaderNo(GrdTransport);

            SW.SWGridColor(GrdType);
            SW.SWRowHeaderNo(GrdType);
            FillGrid();
            GrdTransport.Rows.Clear();
            RevNo();
            SW.SetFunctionalrights("Costing", "Process Cost Std-Transport");
            StrAction = "Save";
        }

        protected void RevNo()
        {
            DataTable Dtbank = new DataTable();
            DataTable Dt = new DataTable();
            Dtbank = BL.TransportCost("No", "", "", "", "", Dt, "", 1, 1);

            if (Dtbank.Rows.Count > 0)
            {
                if (Dtbank.Rows[0][0].ToString() != "")
                {
                    int RevNo = Convert.ToInt32(Dtbank.Rows[0][0].ToString()) + 1;
                    TxtRevNo.Text = RevNo.ToString();
                }
                else
                {
                    TxtRevNo.Text = "1";
                }
            }
            else
            {
                TxtRevNo.Text = "1";
            }
            TxtRevDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }



        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void GrdLocation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                        FrmV.Show(this);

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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                    FrmV.Show(this);
                    e.Handled = true;


                }
                e.Handled = true;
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
                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from  Tbl_CustomerHt ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Product":
                        SW.SWComSearch("select  distinct ProductNo,ProductName from Tbl_ProductDetailsHd", "Product", "ProductNo", "ProductName", this, "", "Product No", "Product Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "RevNo":
                        SW.SWComSearch("select  distinct RevNo,RevDate,CustCode,CustName from Tbl_TransportCostHd", "RevNo", "RevNo", "RevDate", this, "", "Rev No", "Rev Date", "Desc", "CustCode", "Customer Code", "CustName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "RevNoProcess":
                        SW.SWComSearch("select  distinct RevNo,RevDate,CustCode,CustName from Tbl_TransportCostHd", "RevNoProcess", "RevNo", "RevDate", this, "", "Rev No", "Rev Date", "Desc", "CustCode", "Customer Code", "CustName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {


                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustname.Text = FrmView.ListSubVar;
                        break;


                    case "Product":
                        int RowCount = GrdTransport.RowCount;
                        if ((GrdTransport.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdTransport, FrmView.listvar, 0))
                            {
                                RowCount = GrdTransport.RowCount;
                                GrdTransport.Rows.Add();
                                GrdTransport.Rows[RowCount - 1].Cells["ProductCode"].Value = FrmView.listvar;
                                GrdTransport.Rows[RowCount - 1].Cells["ProductName"].Value = FrmView.ListSubVar;
                                GrdTransport.Rows[RowCount - 1].Cells["VehicleType"].Selected = true;
                                GrdTransport.CurrentCell = GrdTransport.Rows[RowCount - 1].Cells["VehicleType"];
                            }
                            else
                            {
                                MessageBox.Show("This Product Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdTransport, FrmView.listvar, 0))
                            {
                                GrdTransport.CurrentRow.Cells["ProductCode"].Value = FrmView.listvar;
                                GrdTransport.CurrentRow.Cells["ProductName"].Value = FrmView.ListSubVar;
                                GrdTransport.CurrentRow.Cells["VehicleType"].Selected = true;
                                GrdTransport.CurrentCell = GrdTransport.CurrentRow.Cells["VehicleType"];
                            }
                            else
                            {
                                MessageBox.Show("This Product Already Exists", SW.strCompanyName);
                            }
                        }
                        break;



                    case "RevNo":
                        TxtSTranNo.Text = FrmView.listvar;
                        break;

                    case "RevNoProcess":
                        txtRevisionNo.Text = FrmView.listvar;
                        break;




                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTransport_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdTransport.CurrentCell.ColumnIndex == 0)
                {

                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTransport_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdTransport.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdTransport, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdTransport.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                        FrmV.Show(this);
                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdTransport.Rows.Insert(GrdTransport.CurrentRow.Index, DataGrid);
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdTransport);
                }
                SW.SWRowHeaderNo(GrdTransport);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTransport_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdTransport.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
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

        private void GrdTransport_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdTransport.RowCount > 1)
            {
                LblGrdHlp.Visible = true;
            }
            else
            {
                LblGrdHlp.Visible = false;
            }
            LblInsRow.Visible = true;
            if (GrdTransport.CurrentCell.ColumnIndex == 0)
            {
                label8.Visible = true;
            }

        }

        private void GrdTransport_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdTransport.RowCount > 1)
            {
                LblGrdHlp.Visible = true;
            }
            else
            {
                LblGrdHlp.Visible = false;
            }
            LblInsRow.Visible = true;
            if (GrdTransport.CurrentCell.ColumnIndex == 0)
            {
                label8.Visible = false;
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

                //if (SW.ValidateForm(this))
                //{
                if (SW.SWGridValidate(GrdTransport))
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        SW.SWFormButtonStatus(this, StrAction);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdTransport.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        FillGrid();
                        RevNo();
                        BtnSubmit.Enabled = true;
                    }
                }
                //}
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
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "I";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "U";
                    InsertTable(FlagType);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                RevNo();

            }
            DataTable DtInsert = new DataTable();
            DataTable InsertDt = new DataTable();
            DataTable DtData = new DataTable();

            DataRow DRow1 = null;

            DtData.Columns.Add(new DataColumn("Snos", typeof(int)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProductNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Productname", typeof(string)));
            DtData.Columns.Add(new DataColumn("VehicleType", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightOnwards", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightReturns", typeof(string)));
            DtData.Columns.Add(new DataColumn("NoOfCompPerVehicle", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransCostOnwards", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransCostReturns", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransCostTotal", typeof(string)));
            DtData.Columns.Add(new DataColumn("HandlingCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransportCost", typeof(string)));
            for (int i = 0; i < GrdTransport.RowCount - 1; i++)
            {
                DRow1 = DtData.NewRow();
                DRow1["RevNo"] = Convert.ToString(TxtRevNo.Text);
                DRow1["ProductNo"] = Convert.ToString(GrdTransport.Rows[i].Cells["ProductCode"].Value);
                DRow1["Productname"] = Convert.ToString(GrdTransport.Rows[i].Cells["ProductName"].Value);
                DRow1["VehicleType"] = Convert.ToString(GrdTransport.Rows[i].Cells["VehicleType"].Value);
                DRow1["FreightOnwards"] = Convert.ToString(GrdTransport.Rows[i].Cells["FrightOnwards"].Value);
                DRow1["FreightReturns"] = Convert.ToString(GrdTransport.Rows[i].Cells["FrightReturns"].Value);
                DRow1["NoOfCompPerVehicle"] = Convert.ToString(GrdTransport.Rows[i].Cells["NoOfCom"].Value);
                DRow1["TransCostOnwards"] = Convert.ToString(GrdTransport.Rows[i].Cells["TranscostOnwards"].Value);
                DRow1["TransCostReturns"] = Convert.ToString(GrdTransport.Rows[i].Cells["TransCostReturns"].Value);
                DRow1["TransCostTotal"] = Convert.ToString(GrdTransport.Rows[i].Cells["TranCostTotal"].Value);
                DRow1["HandlingCost"] = Convert.ToString(GrdTransport.Rows[i].Cells["HeadingCost"].Value);
                DRow1["TransportCost"] = Convert.ToString(GrdTransport.Rows[i].Cells["TransportCost"].Value);
                DRow1["Snos"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow1);
                DtAllocate1 = DtData;

            }

            DtAllocate1 = DtData;
            DtInsert = BL.TransportCost(FlagType, TxtRevNo.Text, TxtRevDate.Text, TxtCustCode.Text, TxtCustname.Text, DtAllocate1, "", 1, 1);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdTransport.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                SW.SetFunctionalrights("Costing", "Process Cost Std-Transport");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                RevNo();
                //SW.SWFormButtonStatus(this, "Save");

                //  FillGrid();


            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Costing", "Process Cost Std-Transport");
                  
                    StrAction = "Cancel";
                    //  SW.SWFormButtonStatus(this, StrAction);
                    GrdTransport.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    RevNo();
                    BtnSubmit.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void Calculations()
        {
            double TransOnwards, Transreturn, Transtotal, TransHeading, Overall = 0;
            TransOnwards = Convert.ToDouble(GrdTransport.CurrentRow.Cells["TranscostOnwards"].Value);
            Transreturn = Convert.ToDouble(GrdTransport.CurrentRow.Cells["TransCostReturns"].Value);
            TransHeading = Convert.ToDouble(GrdTransport.CurrentRow.Cells["HeadingCost"].Value);
            Transtotal = TransOnwards + Transreturn;
            GrdTransport.CurrentRow.Cells["TranCostTotal"].Value = Transtotal;
            Overall = TransOnwards + Transreturn + TransHeading;
            GrdTransport.CurrentRow.Cells["TransportCost"].Value = Overall;

        }

        private void GrdTransport_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdTransport.CurrentRow.Cells["ProductCode"].Value) != "")
            {
                if (GrdTransport.CurrentCell.ColumnIndex == 6 || GrdTransport.CurrentCell.ColumnIndex == 7 || GrdTransport.CurrentCell.ColumnIndex == 9)
                {
                    Calculations();
                }
            }
        }

        private void FillGrid()
        {
            GrdType.Rows.Clear();
            DataTable DS = new DataTable();
            DataTable DS1 = new DataTable();
            DataTable DS2 = new DataTable();
            DS = BL.TransportCost("S2", TxtRevNo.Text, TxtRevDate.Text, TxtCustCode.Text, TxtCustname.Text, DS1, "", 1, 1);
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DS.Rows[i]["RevNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DS.Rows[i]["CustCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DS.Rows[i]["CustName"].ToString();

                }
            }
            SW.SWRowHeaderNo(GrdType);

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSTranNo.Clear();
            FillGrid();

        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells["RevN"].Value) != "" || Convert.ToString(GrdType.CurrentRow.Cells["RevN"].Value) != null)
                {
                    if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Costing", "Process Cost Std-Transport");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtRevNo.Text = Convert.ToString(GrdType.CurrentRow.Cells["RevN"].Value);
                        TxtRevDate.Text = Convert.ToString(GrdType.CurrentRow.Cells["RevDate"].Value);
                        TxtCustCode.Text = Convert.ToString(GrdType.CurrentRow.Cells["CustCode"].Value);
                        TxtCustname.Text = Convert.ToString(GrdType.CurrentRow.Cells["CustName"].Value);
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells["RevN"].Value));
                        tbCntrlStax.SelectedTab = Add;
                        //SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;

                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Costing", "Process Cost Std-Transport");
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DataTable DS1 = new DataTable();
                            DeleteDtData = BL.TransportCost("D", Convert.ToString(GrdType.CurrentRow.Cells["RevN"].Value), "", "", "", DS1, "SWOT", 1, 1);
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                FillGrid();
                                TxtSTranNo.Clear();
                                StrAction = "Submit";
                                BtnSubmit.Text = "&Submit";
                                RevNo();
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);

                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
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

        public void DisplayDtTable(String ProductNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DataTable DS1 = new DataTable();
                DataTable DS2 = new DataTable();
                GrdTransport.Rows.Clear();
                DS = BL.TransportCost("S1", ProductNo, "", "", "", DS1, "", 1, 1);
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdTransport.Rows.Add();
                        GrdTransport.Rows[i].Cells["ProductCode"].Value = DS.Rows[i]["ProductNo"].ToString();
                        GrdTransport.Rows[i].Cells["ProductName"].Value = DS.Rows[i]["Productname"].ToString();
                        GrdTransport.Rows[i].Cells["VehicleType"].Value = DS.Rows[i]["VehicleType"].ToString();
                        GrdTransport.Rows[i].Cells["FrightOnwards"].Value = DS.Rows[i]["FreightOnwards"].ToString();
                        GrdTransport.Rows[i].Cells["FrightReturns"].Value = DS.Rows[i]["FreightReturns"].ToString();
                        GrdTransport.Rows[i].Cells["NoOfCom"].Value = DS.Rows[i]["NoOfCompPerVehicle"].ToString();
                        GrdTransport.Rows[i].Cells["TranscostOnwards"].Value = DS.Rows[i]["TransCostOnwards"].ToString();
                        GrdTransport.Rows[i].Cells["TransCostReturns"].Value = DS.Rows[i]["TransCostReturns"].ToString();
                        GrdTransport.Rows[i].Cells["TranCostTotal"].Value = DS.Rows[i]["TransCostTotal"].ToString();
                        GrdTransport.Rows[i].Cells["HeadingCost"].Value = DS.Rows[i]["HandlingCost"].ToString();
                        GrdTransport.Rows[i].Cells["TransportCost"].Value = DS.Rows[i]["TransportCost"].ToString();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                    //  SW.SWFormButtonStatus(this, "Cancel");

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdCaliEnt.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        RevNo();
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

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("RevNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtSTranNo_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtSTranNo_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("RevNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                        FrmV.Show(this);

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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("RevNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                    FrmV.Show(this);
                    e.Handled = true;


                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtSTranNo.Text != "")
            {
                GrdType.Rows.Clear();
                DataTable DS = new DataTable();
                DataTable DS1 = new DataTable();
                DS = BL.TransportCost("SE", TxtSTranNo.Text, "", "", "", DS1, "", 1, 1);
                if (DS.Rows.Count > 0)
                {
                    for (int i = 0; i < DS.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = DS.Rows[i]["RevNo"].ToString();
                        GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                        GrdType.Rows[i].Cells[2].Value = DS.Rows[i]["CustCode"].ToString();
                        GrdType.Rows[i].Cells[3].Value = DS.Rows[i]["CustName"].ToString();

                    }
                }
                SW.SWRowHeaderNo(GrdType);

            }
        }

        private void GrdTransport_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdTransport);
        }

        private void GrdTransport_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdTransport);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRTranCost.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.TransportCost("TransportProcess", txtRevisionNo.Text, "", "", "", dt, "", 1, 1);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRTranCost.Rows.Add();
                    GrdRTranCost[i, 1] = dt.Rows[i - 1]["RevNo"].ToString();
                    GrdRTranCost[i, 2] = dt.Rows[i - 1]["RevDate"].ToString();
                    GrdRTranCost[i, 3] = dt.Rows[i - 1]["CustCode"].ToString();
                    GrdRTranCost[i, 4] = dt.Rows[i - 1]["CustName"].ToString();
                    GrdRTranCost[i, 5] = dt.Rows[i - 1]["ProductNo"].ToString();
                    GrdRTranCost[i, 6] = dt.Rows[i - 1]["Productname"].ToString();
                    GrdRTranCost[i, 7] = dt.Rows[i - 1]["VehicleType"].ToString();
                    GrdRTranCost[i, 8] = dt.Rows[i - 1]["FreightOnwards"].ToString();
                    GrdRTranCost[i, 9] = dt.Rows[i - 1]["FreightReturns"].ToString();
                    GrdRTranCost[i, 10] = dt.Rows[i - 1]["NoOfCompPerVehicle"].ToString();
                    GrdRTranCost[i, 11] = dt.Rows[i - 1]["TransCostOnwards"].ToString();
                    GrdRTranCost[i, 12] = dt.Rows[i - 1]["TransCostReturns"].ToString();
                    GrdRTranCost[i, 13] = dt.Rows[i - 1]["TransCostTotal"].ToString();
                    GrdRTranCost[i, 14] = dt.Rows[i - 1]["HandlingCost"].ToString();
                    GrdRTranCost[i, 15] = dt.Rows[i - 1]["TransportCost"].ToString();

                    j++;
                }
                SW.SWRowHeaderNocomp(GrdRTranCost);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRTranCost.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtRevisionNo.Clear();
            GrdRTranCost.Rows.Count = 1;
        }

        private void txtRevisionNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("RevNoProcess");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
            FrmV.Show(this);
        }

        private void txtRevisionNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("RevNoProcess");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                    FrmV.Show(this);

                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void txtRevisionNo_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void txtRevisionNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {

                Callsearch("RevNoProcess");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TransportCost");
                FrmV.Show(this);
                e.Handled = true;


            }
            e.Handled = true;
        }

        private void txtRevisionNo_Leave(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

    }
}
