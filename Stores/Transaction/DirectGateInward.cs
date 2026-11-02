using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class DirectGateInward : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int IncNo;
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();

        public DirectGateInward()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void DirectGateInward_Load(object sender, EventArgs e)
        {
            //SW.SetFunctionalrights("Stores", "Gate Inward");
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");

            //IncNo = SW.SWGetMaxCode("Tbl_DirectGateInward", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
           // TxtBillNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            TxtBillDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtBillDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtBillDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                    FrmV.ShowDialog(this);
                    CodeGen();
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

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                            FrmV.ShowDialog(this);
                            CodeGen();
                        }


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

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    
                    //IncNo = SW.SWGetMaxCode("Tbl_DirectGateInward", "ID", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                
                    //TxtInwardNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtBillDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    //TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtInwardDate.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtInwardDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}


                    //if (CmbVendorType.Text == "")
                    //{
                    //    CmbVendorType.Text = "Supplier";
                    //}


                    //CmbVendorType.Focus();
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Location":
                    SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Vender":
                    if (CmbVendorType.Text == "Customer" || CmbVendorType.Text == "Sales Return")
                    {
                        SW.SWComSearch("select distinct  CustomerCode,CustomerName  from Tbl_CustomerHt ", "Vender", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbVendorType.Text == "Returnable GRN" || CmbVendorType.Text == "Petty Cash")
                    {
                        SW.SWComSearch("select distinct  CustomerCode,CustomerName  from viwAllVendors ", "Vender", "CustomerCode", "CustomerName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbVendorType.Text == "Service Po")
                    {
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd  where Approval=1 ", "Vender", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbVendorType.Text == "")
                    {
                        SW.SWComSearch(" Select * from (select distinct  CustomerCode,CustomerName ,CustomerType from viwAllVendors  where CustomerType<>'') as a where 1=1", "Vender", "CustomerCode", "CustomerName", this, "where", "Vendor Code", "Vendor Name", "Desc", "CustomerType", "Vrndor Type", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd  where PartyType='" + CmbVendorType.Text + "' ", "Vender", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "PurchaseBy":
                    SW.SWComSearch("Select EmployeeCode,EmployeeName from tbl_employeemaster where WorkingStatus='Active'", "PurchaseBy", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SBillNo":
                    SW.SWComSearch("select distinct BillNo,BillDate from Tbl_DirectGateInward where 1=1 ", "SBillNo", "BillNo", "BillDate", this, "where", "Bill No", "Bill Date", "Asc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;

                case "PurchaseBy":
                    //TxtPurchaseByCode.Text = FrmView.listvar;
                    TxtPurchaseByName.Text = FrmView.ListSubVar;
                    break;

                case "Vender":
                    TxtVendorCode.Text = FrmView.listvar;
                    TxtVendorName.Text = FrmView.ListSubVar;
                    break;

                case "SBillNo":
                    textBox1.Text = FrmView.listvar;
                    break;

            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCostCategory(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCostCategory(StrFlagtype);
            }
        }

        private void InsertCostCategory(String Type)
        
        {
            DataTable DtData = new DataTable();
            //DataTable DtData6 = new DataTable();
            //DataTable DtData5 = new DataTable();
            DataTable DtAllocate = new DataTable();
            //DataTable DtAllocate6 = new DataTable();
            //DataTable DtAllocate5 = new DataTable();
            //DataRow DRow = null;
            //DataRow DRow5 = null;
            //DataRow DRow6 = null;

         
            dt.Rows.Clear();
            dt = BL.DirectGateInward(TxtLocationCode.Text, TxtBillNo.Text, TxtBillDate.Text, CmbVendorType.Text, TxtVendorCode.Text,
            TxtVendorName.Text,TxtPurchaseByName.Text,TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName,
            Convert.ToDateTime(SW.SWDateNow()), Type, ICRNo.Text,ICRDate.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                //DtAllocate.Rows.Clear();
                //DtData.Rows.Clear();
                //DtAllocate6.Rows.Clear();
                //DtData6.Rows.Clear();
                //DtAllocate5.Rows.Clear();
                //DtData5.Rows.Clear();              
                //TxtBillNo.Text = "";
                //TxtVendorCode.Text = "";
           

                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Stores", "Gate Inward");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtLocationCode.Focus();
               
                CodeGen();              
                CmbVendorType.SelectedIndex = -1;             
                CmbVendorType.Enabled = true;

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Vender");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                    FrmV.ShowDialog(this);
                    CodeGen();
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

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("Vender");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                            FrmV.ShowDialog(this);
                            CodeGen();
                        }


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

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Vender");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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

        private void TxtPurchaseByName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("PurchaseBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                    FrmV.ShowDialog(this);
                    CodeGen();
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

        private void TxtPurchaseByName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("PurchaseBy");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                            FrmV.ShowDialog(this);
                            CodeGen();
                        }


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

        private void TxtPurchaseByName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("PurchaseBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                   // SW.SetFunctionalrights("Quality", "Reason Master");
                    SW.SWFormButtonStatus(this, StrAction);
                    //TxtReasonCode.ReadOnly = false;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                   // TxtReasonName.Focus();
                    FillGrid();
                    //Codegen();
                    //CmbType.SelectedIndex = -1;
                }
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
            GrdSJournal.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectDirectGateInward("", "Load");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSJournal.Rows.Add();
                    GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["BillNo"].ToString();
                    GrdSJournal.Rows[i].Cells[1].Value = dt.Rows[i]["BillDate"].ToString();
                   // GrdGateInward.Rows[i].Cells[2].Value = dt.Rows[i]["ReasonType"].ToString();
                }
            }
        }

        private void DirectGateInward_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                txtSBillNo.Clear();
                FillGrid();
                txtSBillNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtSBillNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtSBillNo.Text != "")
                {
                    GrdGateInward.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectDirectGateInward(txtSBillNo.Text, "Select");
                    int row = dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdGateInward.Rows.Add();
                            GrdGateInward.Rows[i].Cells[0].Value = dt.Rows[i]["BillNo"].ToString();
                            GrdGateInward.Rows[i].Cells[1].Value = dt.Rows[i]["BillDate"].ToString();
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

        private void GrdGateInward_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdGateInward.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdGateInward.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdGateInward.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        //SW.SetFunctionalrights("Quality", "Reason Master");
                        SW.SWFormButtonStatus(this, StrAction);

                        txtSBillNo.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells[0].Value);
                        DisplayHeaderTable(txtSBillNo.Text, "SelectHeader");
                       // txtSBillNo.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells[0].Value);
                        //TxtReasonName.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells[1].Value);
                        //CmbType.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells[2].Value);
                        //SW.SetFunctionalrights("Quality", "Reason Master");
                        TblGateInward.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        txtSBillNo.ReadOnly = true;
                        //TxtReasonName.Focus();
                    }
                    else if (GrdGateInward.CurrentCell.ColumnIndex == 3)
                    {
                        StrAction = "Delete";
                        // SW.SetFunctionalrights("Quality", "Reason Master");
                        SW.SWFormButtonStatus(this, StrAction);

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectDirectGateInward(Convert.ToString(GrdGateInward.CurrentRow.Cells[0].Value),"Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                SW.SWCntrlsClear(this);
                                FillGrid();
                                //Codegen();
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

        private void TblGateInward_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblGateInward.SelectedTab.Text == "Edit")
                {
                    GrdSJournal.Rows.Clear();
                    SW.SWCntrlsClear(this);
                   // CmbPoType.Enabled = true;
                    StrAction = "Save";
                    FillGrid();
                    //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
                   // filter();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdSJournal.Rows.Clear();
                        SW.SWCntrlsClear(this);
                       // CmbPoType.Enabled = true;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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

        public void DisplayHeaderTable(String GaugeCode, String Type)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectDirectGateInward(GaugeCode, "SelectHeader");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        TxtLocationCode.Text = DT.Rows[i]["LocationCode"].ToString();

                        TxtLocationName.Text = DT.Rows[i]["LocationName"].ToString();
                        TxtBillNo.Text = DT.Rows[i]["BillNo"].ToString();
                        TxtVendorCode.Text = DT.Rows[i]["VendorCode"].ToString();
                        TxtVendorName.Text = DT.Rows[i]["VendorName"].ToString();
                        TxtRemarks.Text = DT.Rows[i]["Remarks"].ToString();
                        CmbVendorType.Text = DT.Rows[i]["VendorType"].ToString();
                        TxtBillDate.Text = DT.Rows[i]["BillDate"].ToString();
                        TxtPurchaseByName.Text = DT.Rows[i]["PurchaseByName"].ToString();
                        ICRNo.Text = DT.Rows[i]["ICRNo"].ToString();
                        ICRDate.Text = DT.Rows[i]["ICRDate"].ToString();

                    }    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSBillNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("SBillNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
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

        private void txtSBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("SBillNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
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

        private void txtSBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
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

        //private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        ICRDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void DTP1_ValueChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        TxtBillDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");

        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("SBillNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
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

        private void textBox1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("SBillNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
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

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DirectGateInward");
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

        private void GrdSJournal_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdSJournal.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        //SW.SetFunctionalrights("Quality", "Reason Master");
                        SW.SWFormButtonStatus(this, StrAction);

                        txtSBillNo.Text = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
                        DisplayHeaderTable(txtSBillNo.Text, "SelectHeader");
                        // txtSBillNo.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells[0].Value);
                        //TxtReasonName.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells[1].Value);
                        //CmbType.Text = Convert.ToString(GrdGateInward.CurrentRow.Cells[2].Value);
                        //SW.SetFunctionalrights("Quality", "Reason Master");
                        TblGateInward.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        txtSBillNo.ReadOnly = true;
                        //TxtReasonName.Focus();
                    }
                    else if (GrdSJournal.CurrentCell.ColumnIndex == 3)
                    {
                        StrAction = "Delete";
                        // SW.SetFunctionalrights("Quality", "Reason Master");
                        SW.SWFormButtonStatus(this, StrAction);

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectDirectGateInward(Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                SW.SWCntrlsClear(this);
                                FillGrid();
                                //Codegen();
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

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (textBox1.Text != "")
                {
                    GrdSJournal.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectDirectGateInward(textBox1.Text, "Select");
                    int row = dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSJournal.Rows.Add();
                            GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["BillNo"].ToString();
                            GrdSJournal.Rows[i].Cells[1].Value = dt.Rows[i]["BillDate"].ToString();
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

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                textBox1.Clear();
                FillGrid();
                textBox1.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtBillDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            ICRDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }



    }
}
