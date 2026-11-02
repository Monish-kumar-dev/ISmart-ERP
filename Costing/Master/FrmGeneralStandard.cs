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
    public partial class FrmGeneralStandard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;

        DataTable DtData = new DataTable();
        DataTable Dt1 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        public FrmGeneralStandard()
        {
            InitializeComponent();
        }

        private void FrmGeneralStandard_Load(object sender, EventArgs e)
        {
           
            SW.SWRowHeaderNo(GrdGenStd);
            SW.SWRowHeaderNo(GrdType);
            SW.SWGridColor(GrdGenStd);
            SW.SWGridColor(GrdType);
            SW.SetFunctionalrights("Costing", "General Standards");
            StrAction = "Save";
            BtnSubmit.Text = "&Submit";
            SW.SWFormButtonStatus(this, "Save");
            Codegen();
            DataTable DtIn = new DataTable();
            DtIn.Columns.Add(new DataColumn("SNo", typeof(string)));
            DtIn.Columns.Add(new DataColumn("RevNo", typeof(string)));
            DtIn.Columns.Add(new DataColumn("StandardCode", typeof(string)));
            DtIn.Columns.Add(new DataColumn("StandardName", typeof(string)));
            DtIn.Columns.Add(new DataColumn("MRPStd", typeof(string)));
        }

        protected void Codegen()
        {
            DataTable Dt = new DataTable();
            DataTable Dt2 = new DataTable();
            Dt2.Rows.Clear();
            Dt = BL.InsertCostStdHt("No", "", "", "", "", Dt2, "User", 1, 1);
            if (Dt.Rows.Count > 0)
            {
                if (Dt.Rows[0][0].ToString() != "")
                {
                    int RevNo = Convert.ToInt32(Dt.Rows[0][0].ToString()) + 1;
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
            TxtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
        }

        private void TbCtrlGenStd_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlGenStd.SelectedTab.Text == "Edit")
                {
                 
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    GrdGenStd.Rows.Clear();
                  //  SW.SWFormButtonStatus(this, "Cancel");

                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        GrdGenStd.Rows.Clear();
                        SW.SWCntrlsClear(this);
                         StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        Codegen();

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

        private void GrdGenStd_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdGenStd.RowCount > 1)
            {
                LblGrdHlp.Visible = true;
            }
            else
            {
                LblGrdHlp.Visible = false;
            }
            //for (int i = 0; i < GrdGenStd.Rows.Count - 1; i++)
            //{
            //    if (Convert.ToDouble(GrdGenStd.Rows[i].Cells[2].Value) > 100)
            //    {
            //        MessageBox.Show("Percentage should not be greater than 100");
            //        GrdGenStd.Rows[i].Cells[2].Value = 0;
            //    }
            //}
            LblInsRow.Visible = true;
        }

        private void GrdGenStd_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
            if (GrdGenStd.RowCount > 1)
            {
                LblGrdHlp.Visible = true;
            }
            else
            {
                LblGrdHlp.Visible = false;
            }
            //for (int i = 0; i < GrdGenStd.Rows.Count - 1; i++)
            //{
            //    if (Convert.ToDouble(GrdGenStd.Rows[i].Cells[2].Value) > 100)
            //    {
            //        MessageBox.Show("Percentage should not be greater than 100");
            //        GrdGenStd.Rows[i].Cells[2].Value = 0;
            //    }
            //}
            LblInsRow.Visible = false;
           }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGenStd_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdGenStd.RowCount > 1)
                    {
                        SW.STRowDelete(GrdGenStd);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdGenStd.Rows.Insert(GrdGenStd.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdGenStd, 0, 13);
                }

                SW.SWRowHeaderNo(GrdGenStd);
            }
            catch (Exception ex)
            {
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
            
                
                
                if (SW.SWGridValidate(GrdGenStd))
                {
                    if (SW.ValidateForm(this))
                    {
                        for (int i = 0; i < GrdGenStd.Rows.Count-1 ; i++)
                        {
                            if (Convert.ToDouble(GrdGenStd.Rows[i].Cells[2].Value) > 100)
                            {
                                MessageBox.Show("Percentage should not be greater than 100");
                                GrdGenStd.Rows[i].Cells[2].Value = 0;
                                return;
                            }
                        }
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {

            if (StrAction == "Save")
            {
                Codegen();
            }
            DataTable DtInsert = new DataTable();
            string com = TxtRevNo.Text;

            DtAllocate.Rows.Clear();
            DataRow DRow = null;
            DataTable DtIn = new DataTable();
            DtIn.Columns.Add(new DataColumn("SNo", typeof(string)));
            DtIn.Columns.Add(new DataColumn("RevNo", typeof(string)));
            DtIn.Columns.Add(new DataColumn("StandardCode", typeof(string)));
            DtIn.Columns.Add(new DataColumn("StandardName", typeof(string)));
            DtIn.Columns.Add(new DataColumn("MRPStd", typeof(string)));


            for (int i = 0; i < GrdGenStd.RowCount - 1; i++)
            {
                DRow = DtIn.NewRow();
                DRow["RevNo"] = Convert.ToString(com);
                DRow["StandardCode"] = Convert.ToString(GrdGenStd.Rows[i].Cells["StdCode"].Value);
                DRow["StandardName"] = Convert.ToString(GrdGenStd.Rows[i].Cells["StdName"].Value);
                DRow["MRPStd"] = Convert.ToString(GrdGenStd.Rows[i].Cells["MrpStd"].Value);
                DRow["SNo"] = Convert.ToInt32(i + 1);
                DtIn.Rows.Add(DRow);
                DtAllocate = DtIn;
            }



            DtInsert = BL.InsertCostStdHt(FlagType, TxtRevNo.Text, TxtRevDate.Text, "", "", DtAllocate, "", 1, 1);
            string ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
               // MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "General Standards");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, StrAction);
                BtnSubmit.Text = "&Submit";
                TxtRevNo.ReadOnly = true;
                GrdGenStd.Rows.Clear();
              
                Codegen();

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
                SW.SetFunctionalrights("Costing", "General Standards");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdGenStd.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    Codegen();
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
            try
            {
                GrdType.Rows.Clear();
                DataTable Dt = new DataTable();
                DataTable Dtfill = new DataTable();
                Dt = BL.InsertCostStdHt("S1", "", "", "", "", Dtfill, "User", 1, 1);
                int row = Dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = Dt.Rows[i]["RevNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = Dt.Rows[i]["StandardCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = Dt.Rows[i]["StandardName"].ToString();
                    GrdType.Rows[i].Cells[4].Value = Dt.Rows[i]["MRPStd"].ToString();
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Costing", "General Standards");
                        //FrmCaliEntry_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtRevNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        TxtRevDate.Text = Convert.ToDateTime( Convert.ToString(GrdType.CurrentRow.Cells[1].Value)).ToString("dd/MM/yyyy");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"SelectDt");
                        TbCtrlGenStd.SelectedTab = Add;
                        TxtRevNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Costing", "General Standards");

                        StrAction = "Delete";
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        TxtRevNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                       
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {       String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                DeleteDtData = BL.InsertCostStdHt("Delete",TxtRevNo.Text,"","","",new DataTable(),"SWOT",1,1);
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtsRevNo.Clear();
                                    FillGrid();
                                    Codegen();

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

        public void DisplayDtTable(String RevNo, String FlagType)
        {
            try
            {
                GrdGenStd.Rows.Clear();
                SqlConnection con;
                con = SW.SwotConnection();
                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();
                ds = BL.InsertCostStdHt("SE", RevNo, "", "", "", Selectdt, "SWOT", 1, 1);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdGenStd.Rows.Add();
                        GrdGenStd.Rows[i].Cells["StdCode"].Value = ds.Rows[i]["StandardCode"].ToString();
                        GrdGenStd.Rows[i].Cells["StdName"].Value = ds.Rows[i]["StandardName"].ToString();
                        GrdGenStd.Rows[i].Cells["MrpStd"].Value = ds.Rows[i]["MRPStd"].ToString();
                   }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGenStd_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdGenStd_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGenStd);
        }

        private void GrdGenStd_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGenStd);
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void TxtsRevNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("RevNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GenStdRevNo");
            FrmV.ShowDialog(this);
        }

        private void TxtsRevNo_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtsRevNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RevNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GenStdRevNo");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void TxtsRevNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RevNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GenStdRevNo");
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

        private void TxtsRevNo_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "RevNo":
                        SW.SWComSearch("SELECT distinct A.RevNo ,a.RevDate,a.StandardCode,a.StandardName,a.MRPStd FROM Tbl_CostStdHd A ", "RevNo", "A.RevNo", "a.RevDate", this, "", "Rev No", "Rev Date", "Desc", "a.StandardCode", "Standard Code", "a.StandardName", "Standard Name", "a.MRPStd", "MRP Std", "", "", "", "", "", 0, "");
                        break;

                    case "ReNo":
                        SW.SWComSearch("SELECT distinct A.RevNo ,a.RevDate,a.StandardCode,a.StandardName,a.MRPStd FROM Tbl_CostStdHd A ", "ReNo", "A.RevNo", "a.RevDate", this, "", "Rev No", "Rev Date", "Desc", "a.StandardCode", "Standard Code", "a.StandardName", "Standard Name", "a.MRPStd", "MRP Std", "", "", "", "", "", 0, "");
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
                    case "RevNo":
                      TxtsRevNo.Text = FrmView.listvar;
                       break;
                    //case "ReNo":
                    //   txtrvno.Text = FrmView.listvar;
                    //    break;
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsRevNo_TextChanged(object sender, EventArgs e)
        {

            try
            {
                GrdType.Rows.Clear();
                DataTable Dt = new DataTable();
                DataTable Dtfill1 = new DataTable();
                Dt = BL.InsertCostStdHt("SE",TxtsRevNo.Text, "", "", "", Dtfill1, "User", 1, 1);
                int row = Dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = Dt.Rows[i]["RevNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = Dt.Rows[i]["StandardCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = Dt.Rows[i]["StandardName"].ToString();
                    GrdType.Rows[i].Cells[4].Value = Dt.Rows[i]["MRPStd"].ToString();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtsRevNo.Clear();
            FillGrid();
        }

        private void txtrvno_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ReNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GenStdRevNo");
            FrmV.ShowDialog(this);
        }

        //private void txtrvno_Enter(object sender, EventArgs e)
        //{
        //    kl.Visible = true;
        //}

        private void txtrvno_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ReNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GenStdRevNo");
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
                Callsearch("ReNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GenStdRevNo");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void FrmGeneralStandard_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Costing", "General Standards");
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

        //private void txtrvno_Leave(object sender, EventArgs e)
        //{
        //    kl.Visible = false;
        //}

        //private void btnprocess_Click(object sender, EventArgs e)
        //{
        //    GrdTypes.Rows.Count = 1;
        //    DataTable dt = new DataTable();
        //    DataTable dtL1 = new DataTable();
        //    DataTable dtL2 = new DataTable();
        //    int j = 0;
        //    dt = BL.InsertCostStdHt("RevProcess", txtrvno.Text, "", "", "", new DataTable(), "", 1, 3);
        //    if (dt.Rows.Count > 0)
        //    {
        //        for (int i = 1; i <= dt.Rows.Count; i++)
        //        {
        //            GrdTypes.Rows.Add();
        //            GrdTypes[i, 1] = dt.Rows[i - 1]["RevNo"].ToString();
        //            GrdTypes[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["RevDate"]).ToString("dd/MM/yyyy");
        //            GrdTypes[i, 3] = dt.Rows[i - 1]["StandardCode"].ToString();
        //            GrdTypes[i, 4] = dt.Rows[i - 1]["StandardName"].ToString();
        //            GrdTypes[i, 5] = dt.Rows[i - 1]["MRPStd"].ToString();
        //            j++;
        //        }
        //        SW.SWRowHeaderNocomp(GrdTypes);
        //    }
        //}

        //private void btnrefresh_Click(object sender, EventArgs e)
        //{
        //    txtrvno.Clear();
        //    GrdTypes.Rows.Count = 1;
        //}

        //private void btnexport_Click(object sender, EventArgs e)
        //{
        //    SaveFileDialog sfd = new SaveFileDialog();
        //    sfd.Filter = "Excel (*.xls)|*.xls";
        //    if (sfd.ShowDialog() == DialogResult.OK)
        //    {
        //        GrdTypes.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
        //        System.Diagnostics.Process.Start(sfd.FileName);
        //    }
        //}

      

    }
}
