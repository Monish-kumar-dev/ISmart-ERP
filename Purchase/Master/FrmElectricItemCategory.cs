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
    public partial class FrmElectricItemCategory : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int incno = 0;
        public FrmElectricItemCategory()
        {
            InitializeComponent();
        }
        public void Codegen()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectElectricalsMaster("", "MaxIncNo");

            if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
            {
                 incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                TxtElectricitemCode.Text =  "001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            }
            else
            {
                 incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                TxtElectricitemCode.Text =  Convert.ToString(String.Format("{0:D3}", incno + 1));
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ECode":
                    SW.SWComSearch("select distinct EType,ElectricParameter from Tbl_ElectricParamsCat", "ECode", "EType", "Type", this, "", " Code", " Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ECode":
                    TxtSAreaCode.Text = FrmView.listvar;
                    break;
            }
            
        }

        private void FrmElectricItemCategory_Load(object sender, EventArgs e)
        {
            //Codegen();
            FillGrid();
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
                        if (SW.SWGridValidate(GrdType))
                        {
                        if (TxtElectriccatName.Text != "")
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                Codegen();


                            }
                        }
                        else
                        {
                            MessageBox.Show("Mention Name pl");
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
                InsertEdata(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertEdata(StrFlagtype);
            }
        }
        private void InsertEdata(String Type)
        {
            if (Type == "Insert")
            {
                Codegen();
            }
            //DataTable DtData = new DataTable();
            //DataRow DRow;

            //DataTable DtAllocate = new DataTable();           
            //DtData.Columns.Add(new DataColumn("Type", typeof(String)));
     
            //DtData.Rows.Clear();
            //for (int i = 0; i < GrdType.Rows.Count - 1; i++)
            //{
            //    DRow = DtData.NewRow();
            //    DRow["Type"] = GrdType[i + 1, 1];        

            //    DtData.Rows.Add(DRow);
            //    DtAllocate = DtData;
            //}
            //DtAllocate = DtData;
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();         

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));

            for (int i = 0; i < GrdType.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["Type"] = Convert.ToString(GrdType.Rows[i].Cells[0].Value);               
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //string incNo = TxtElectricitemCode .Text;
            //int inc = Convert.ToInt32(incNo);
            dt = BL.ElectricalsMaster(TxtElectricitemCode.Text, TxtElectriccatName.Text, incno, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdType.Rows.Clear();  
                SW.SetFunctionalrights("Marketing", "ElectricItem");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtElectricitemCode .Focus();
                FillGrid();
                 
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            dt.Rows.Clear();
            //GrdArea.Rows.Clear();
            dt = BL.SelectElectricalsMaster("", "FillGrid");
            GrdArea.DataSource = dt;
           
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSAreaCode.Clear();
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

        private void TxtSAreaCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ECode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricItemCategory");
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

        private void TxtSAreaCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ECode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricItemCategory");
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

        private void TxtSAreaCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ECode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricItemCategory");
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
        public void DisplayDtTable(String Code, String Type)
        {
            GrdType.Rows.Clear();
            string Code1 = Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value);
            dt = BL.SelectElectricalsMaster(Code1,"SelectDt");
            if (dt.Rows.Count > 0)
            {
                GrdType.Rows.Clear();

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["Type"].ToString();                   

                }                
                SW.SWRowHeaderNo(GrdType);
            }
        }
    
        private void GrdArea_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdArea.CurrentRow.Cells[0].Value) != "")
                {
                   

                    if (GrdArea.CurrentCell.ColumnIndex == 0)
                    {
                       // SW.SetFunctionalrights("Warehouse", "Area");
                       
                        StrAction = "Update";
                        TxtElectricitemCode .Text = Convert.ToString(GrdArea.CurrentRow.Cells[0].Value);
                        TxtElectriccatName .Text = Convert.ToString(GrdArea.CurrentRow.Cells[1].Value);
                        dt = BL.SelectElectricalsMaster(Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value), "Select");
                        if (dt.Rows.Count > 0)
                        {
                            TxtElectricitemCode.Text = dt.Rows[0]["EType"].ToString();
                            TxtElectriccatName.Text = dt.Rows[0]["ElectricParameter"].ToString();                          
                        }
                        DisplayDtTable(Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value), "SelectDt");

                        SW.SWFormButtonStatus(this, "Update");
                        
                    }

                    else if (GrdArea.CurrentCell.ColumnIndex == 1)
                    {
                        SW.SetFunctionalrights("Warehouse", "Area");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This Category is moved ", "Tbl_ElectricParamsHd", "Code", (Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value).ToString()), "ItemCategory", (Convert.ToString(GrdArea.CurrentRow.Cells["Column2"].Value).ToString()), "") == true)
                        if (SW.ChkReverseData("This Category is moved ", "Tbl_ElectricParamsHd", "ItemCategory", (Convert.ToString(GrdArea.CurrentRow.Cells["Column2"].Value).ToString()), "", "", "") == true)
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                DeleteDtData = BL.SelectElectricalsMaster(Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value), "Delete");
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
                                SW.SWCntrlsClear(this);
                                FillGrid();

                                Codegen();

                                StrAction = "Save";
                                BtnSubmit.Text = "&Submit";
                            }
                            // FrmUOM_Activated("", e);
                            // SW.SetFunctionalrights("Warehouse", "Area");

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
                    SW.SetFunctionalrights("Warehouse", "Area");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdType.Rows.Clear();
                    StrAction = "Save";
                    TxtElectriccatName.Focus();
                    Codegen();
                    FillGrid();
                   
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

        private void GrdType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdType, 1, 13);
                }                
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdType);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdType.Rows.Insert(GrdType.CurrentRow.Index, DataGrid);
                }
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

        private void TxtElectriccatName_Validated(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {

                //SW.TextValidate(TxtMainGroupCode, 2, 4, "Main Group Code");
                if (SW.ChkRepeatData("Tbl_ElectricParamsCat", "ElectricParameter", TxtElectriccatName.Text))
                {

                }
                else
                {
                    TxtElectriccatName.Clear();
                    TxtElectriccatName.Focus();
                }
            }
              
        }

        private void TxtElectriccatName_Click(object sender, EventArgs e)
        {
            if (StrAction == "Update")
            {
                TxtElectriccatName.ReadOnly = true;
            } 
        }

        private void TxtSAreaCode_TextChanged(object sender, EventArgs e)
        {
            //if (TxtSAreaCode.Text != "")
            //{
            //    dt.Rows.Clear();
            //    dt = BL.SelectElectricalsMaster(TxtSAreaCode.Text, "TechChanged");             
            //    if (dt.Rows.Count > 0)
            //    {
            //        //GrdArea.Rows.Clear();
            //        for (int i = 0; i < dt.Rows.Count; i++)
            //        {
            //           // GrdArea.Rows.Add();
            //            GrdArea.Rows[i].Cells[0].Value = dt.Rows[i]["EType"].ToString();
            //            GrdArea.Rows[i].Cells[1].Value = dt.Rows[i]["ElectricParameter"].ToString();
            //        }
            //    }
            //}
            dt.Rows.Clear();
            //GrdArea.Rows.Clear();
            dt = BL.SelectElectricalsMaster(TxtSAreaCode.Text, "TechChanged");
            GrdArea.DataSource = dt;
        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }


    }
}
