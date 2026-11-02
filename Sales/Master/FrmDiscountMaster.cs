using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmDiscountMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        SqlConnection con;
       

        
        
        public FrmDiscountMaster()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }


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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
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
                    if (SW.ChkReverseData("This Discount", "Tbl_InvoiceDisDetails", "DisCode", TxtDiscountCode.Text, "", "", "Invoice"))
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                   


                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            CodeGen();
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

        private void InsertTable(string FlagType)
        {



            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com = TxtDiscountCode.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DiscountCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Applicable", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            for (int i = 0; i < GrdLocation.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["DiscountCode"] = Convert.ToString(com);
                DRow["LocationCode"] = Convert.ToString(GrdLocation.Rows[i].Cells[0].Value);
                DRow["LocationName"] = Convert.ToString(GrdLocation.Rows[i].Cells[1].Value);

                string ApplicableVal = "0";

                if (Convert.ToBoolean(GrdLocation.Rows[i].Cells[2].Value)==true)
                {
                    ApplicableVal="1";
                }
                else
                {
                    ApplicableVal="0";
                }

                DRow["Applicable"] = ApplicableVal;
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }



                string IncNo2 = TxtDiscountCode.Text.Substring(1, 5); 

                dt = BL.DiscountMaster(TxtDiscountCode.Text,TxtPer.Text,TxtDiscountName.Text,
                SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString("dd/MM/yyyy"), FlagType, Convert.ToInt16(IncNo2),DtAllocate,CboDiscountType.Text);


            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Warehouse", "Discount");
                StrAction = "Save";
                CodeGen();
                SW.SWFormButtonStatus(this, "Save");
                GrdLocation.Rows.Clear();
                FillLocation();
                CboDiscountType.SelectedIndex = -1;
                TxtDiscountCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void CodeGen()
        {

            try
            {
                if (StrAction == "Save")
                {
  
                int IntIncNo = SW.SWGetMaxCode1("Tbl_DiscountMaster", "IncNo", "", "", "", "");
                TxtDiscountCode.Text = "D" + "" + Convert.ToString(String.Format("{0:D5}", IntIncNo));
                FillLocation();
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


        public void DisplayHeaderTable(String LocationCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectdiscountMaster(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
            if (dt.Rows.Count > 0)
            {
                TxtDiscountCode.Text = dt.Rows[0]["DiscountCode"].ToString();
                TxtPer.Text = dt.Rows[0]["percentage"].ToString();
                TxtDiscountName.Text = dt.Rows[0]["DiscountName"].ToString();
                CboDiscountType.Text = dt.Rows[0]["DiscountType"].ToString();
               
            }
        }

        public void DisplayDtTable(String TaxCode2,String Type)
        {
            try
            {
                GrdLocation.Rows.Clear();
                con = SW.SwotConnection();
                con.Open();
                string TaxCode = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                dt = BL.SelectdiscountMaster(TaxCode, "SelectDt");
                if (dt.Rows.Count > 0)
                {
                    GrdLocation.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdLocation.Rows.Add();
                        GrdLocation.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                        GrdLocation.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                        if (dt.Rows[i]["Applicable"].ToString() == "1")
                        {
                            GrdLocation.Rows[i].Cells[2].Value = 1;
                        }
                        else
                        {
                            GrdLocation.Rows[i].Cells[2].Value = 0;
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

        private void FillGrid()
        {
            try
            {
                GrdType.Rows.Clear();
                dt = BL.SelectdiscountMaster("", "Fill");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["DiscountCode"].ToString();
                        GrdType.Rows[i].Cells[1].Value = dt.Rows[i]["DiscountName"].ToString(); ;
                        GrdType.Rows[i].Cells[2].Value = dt.Rows[i]["Percentage"].ToString(); ;
                         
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



        private void FillLocation()
        {
            try
            {
                GrdLocation.Rows.Clear();
                dt = BL.SelectdiscountMaster("", "Location");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdLocation.Rows.Add();
                        GrdLocation.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                        GrdLocation.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString(); ;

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
        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[1].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        // FrmDiscountMaster_Activated("", e);
                        SW.SetFunctionalrights("Warehouse", "Discount");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectDt");
                        tbCntrlStax.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Warehouse", "Discount");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Discount", "Tbl_InvoiceDisDetails", "DisCode", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "Invoice"))
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectdiscountMaster(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Warehouse", "Discount");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdLocation.Rows.Clear();
                    CboDiscountType.SelectedIndex = -1;
                    FillLocation();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSTranNo.Clear();
                GrdType.Rows.Clear();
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "DiscountMaster":
                        SW.SWComSearch("Select DiscountCode,DiscountName,Percentage From Tbl_DiscountMaster", "DiscountMaster", "DiscountCode", "DiscountName", this, "", "Discount Code", "Discount Name", "Asc", "Percentage", "Percentage", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                     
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "DiscountMaster":
                    TxtSTranNo.Text = FrmView.listvar;
                    break;

           

                case "Location":
                    //TxtLocationCode.Text = FrmView.listvar;
                    //TxtLocName.Text = FrmView.ListSubVar;
                    //CodeGen();

                    int RowCount = GrdLocation.RowCount;
                        if ((GrdLocation.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdLocation, FrmView.listvar, 0))
                            {
                                RowCount = GrdLocation.RowCount;
                                GrdLocation.Rows.Add();
                                GrdLocation.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdLocation.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdLocation.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdLocation.CurrentCell = GrdLocation.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Location Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdLocation, FrmView.listvar, 0))
                            {
                                RowCount = GrdLocation.RowCount;
                                GrdLocation.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdLocation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdLocation.CurrentRow.Cells[2].Selected = true;
                                GrdLocation.CurrentCell = GrdLocation.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Location Code Already Exists", SW.strCompanyName);
                            }
                        }

                    break;

               

            
            }
        }

        private void tbCntrlStax_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCntrlStax.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdType.Rows.Clear();
                    FillGrid();
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdTDSEstimation.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdType.Rows.Clear();
                con = SW.SwotConnection();
                DataTable dtf = new DataTable();
                dtf = BL.SelectdiscountMaster(TxtSTranNo.Text, "SelectHd");
                GrdType.Rows.Clear();
                if (dtf.Rows.Count > 0)
                {
                    for (int i = 0; i < dtf.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = dtf.Rows[i]["DiscountCode"].ToString();
                        GrdType.Rows[i].Cells[1].Value = dtf.Rows[i]["DiscountName"].ToString();
                        GrdType.Rows[i].Cells[2].Value = dtf.Rows[i]["Percentage"].ToString();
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

        

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DiscountMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DiscountMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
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
                        Callsearch("DiscountMaster");
                        FrmView Frmv = new FrmView(this, "DiscountMaster");
                        Frmv.ShowDialog();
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

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("DiscountMaster");
                FrmView Frmv = new FrmView(this, "DiscountMaster");
                Frmv.ShowDialog();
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                
                //CodeGennew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTax_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
                {
                    e.Handled = true;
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

        private void TxtTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
                {
                    e.Handled = true;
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
                 
        private void FrmDiscountMaster_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Warehouse", "Discount");
                StrAction = "Save";
                CodeGen();
                SW.SWFormColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLocation);
                SW.SWRowHeaderNo(GrdLocation);
                CboDiscountType.SelectedIndex = -1;
                StrAction = "Save";
                FillGrid();
                SW.SWFormButtonStatus(this, "Save");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDiscountMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("Warehouse", "Discount");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDiscountMaster_Activated(object sender, EventArgs e)
        {
            try
            {
                 
                    MdlAuto.StrDelete = "1";
                    MdlAuto.StrUpate = "1";
                 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
  

       
      
    
        private void TxtPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPer.Text)))
                    {
                        TxtPer.Text = "0.00";
                        TxtPer.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
      
        

        private void GrdLocation_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLocation, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdLocation);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdLocation.Rows.Insert(GrdLocation.CurrentRow.Index, DataGrid);
                }
                

                 
                if (e.KeyCode == Keys.F1)
                {
                    //if (GrdLocation.CurrentCell.ColumnIndex==0)
                    //{
                    //    Callsearch("Location");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DiscountMaster");
                    //    FrmV.ShowDialog(this);
                    // }
                }


                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }
         
 
        

         
        private void GrdLocation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLocation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        

     

    
    
       

        private void TxtDes_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdLocation.Rows.Count - 1; i++)
                {
                    GrdLocation.Rows[i].Cells[2].Value = true;
                }
            }
            else
            {
                for (int i = 0; i < GrdLocation.Rows.Count - 1; i++)
                {
                    GrdLocation.Rows[i].Cells[2].Value = false;
                }
            }
        }

        private void CboDiscountType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }     
    }
}
