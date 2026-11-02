using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmToolMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;        
        DataTable dt = new DataTable();
        int _intIncNo;
        DataRow DRow1;
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();

        public FrmToolMaster()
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

        private void FrmToolMaster_Load(object sender, EventArgs e)
        {
            
            
            
            
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdTool);
                SW.SWRowHeaderNo(GrdTool);
                SW.SWGridColor(GrdSubTool);
                SW.SWRowHeaderNo(GrdSubTool);
             
               // SW.SetFunctionalrights("Warehouse", "UOM");
                DtData1.Columns.Add(new DataColumn("ToolCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ToolQuantity", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SubToolCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ToolValidity", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(string)));
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtToolCode.Focus();
                FillGrid();
                TextBox();
                ComboClear();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TextBox()
        {
            TxtReGrindingQty.Text = "0.00";
            TxtToolCost.Text = "0.00";

        }
        private void ComboClear()
        {
            CmbToolType.SelectedIndex = 0;
            CmbStatus.SelectedIndex = 0;
        }

        private void FrmToolMaster_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmToolMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {                
               // SW.SetFunctionalrights("Warehouse", "UOM");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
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
                if (TxtToolCode.Text == "")
                {
                    MessageBox.Show("Tool Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtToolCode.Focus();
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
                InsertTool(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTool(StrFlagtype);
            }
        }


        private void InsertTool(String FlagType)
        {
            //for (int i = 0; i < GrdSubTool.RowCount - 1; i++)
            //{
            //    DRow1 = DtData1.NewRow();
            //    DRow1["ToolCode"] = TxtToolCode.Text;
            //    DRow1["SubToolCode"] = Convert.ToString(GrdSubTool.Rows[i].Cells["JobcardNo"].Value);
            //    DRow1["Toolvalidity"] = Convert.ToString(GrdSubTool.Rows[i].Cells["ItemCode"].Value);
            //    DtData1.Rows.Add(DRow1);
            //    DtAllocate1 = DtData1;
            //}
            DtAllocate1 = DtData1;

            dt = BL.ToolMaster(TxtToolCode.Text, TxtToolName.Text, TxtGroupCode.Text, TxtToolCost.Text, TxtToolLife.Text, TxtToolSize.Text, TxtSINo.Text,
                CmbToolType.Text, TxtPurchaseDate.Text, TxtReGrindingQty.Text, TxtUOM.Text, CmbStatus.Text, TxtReOrderLevel.Text, TxtRemarks.Text,FlagType,DtAllocate1);

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Warehouse", "UOM");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtToolCode.Focus();
                GrdSubTool.Rows.Clear();
                DtData1.Rows.Clear();
                FillGrid();
                Filter();
                TextBox();
                ComboClear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdTool.Rows.Clear();
            dt = BL.ToolMasterSelect("FillGrid","","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdTool.Rows.Add();
                    GrdTool.Rows[i].Cells[0].Value = dt.Rows[i]["ToolCode"].ToString();
                    GrdTool.Rows[i].Cells[1].Value = dt.Rows[i]["ToolName"].ToString();
                    GrdTool.Rows[i].Cells[2].Value = dt.Rows[i]["UOM"].ToString();
                    GrdTool.Rows[i].Cells[3].Value = dt.Rows[i]["SerialNo"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdTool);
        }

        private void GrdTool_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdTool.CurrentRow.Cells[0].Value) != "")
                {
                  
                   // SW.SetFunctionalrights("Warehouse", "UOM");
                    if (GrdTool.CurrentCell.ColumnIndex == 4)
                    {
                       
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdTool.CurrentRow.Cells["ToolCode"].Value);
                        string sp1 = Convert.ToString(GrdTool.CurrentRow.Cells["SerialNo"].Value);
                        DisplayHeaderTable(sp,sp1);
                        TbTool.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TxtToolCode.Focus();                      
                        Filter();
                        
                    }

                    else if (GrdTool.CurrentCell.ColumnIndex == 5)
                    {
                        
                        SW.SetFunctionalrights("Warehouse", "UOM");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Tool No", "Tbl_FlowProcessTool", "ToolCode", Convert.ToString(GrdTool.CurrentRow.Cells["ToolCode"].Value), "", "", "Flow Process"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.ToolMasterSelect("Delete", Convert.ToString(GrdTool.CurrentRow.Cells[0].Value), Convert.ToString(GrdTool.CurrentRow.Cells[3].Value));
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

        public void DisplayHeaderTable(String ToolCode,String SerialNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.ToolMasterSelect("Select", ToolCode,SerialNo);
                if (Dt.Rows.Count > 0)
                {                    
                    TxtToolCode.Text = Dt.Rows[0]["ToolCode"].ToString();
                    TxtToolName.Text = Dt.Rows[0]["ToolName"].ToString();
                    TxtGroupCode.Text = Dt.Rows[0]["GroupCode"].ToString();
                    TxtToolCost.Text = Dt.Rows[0]["ToolCost"].ToString();
                    TxtToolLife.Text = Dt.Rows[0]["ToolLife"].ToString();
                    TxtToolSize.Text = Dt.Rows[0]["ToolSize"].ToString();
                    TxtSINo.Text = Dt.Rows[0]["SerialNo"].ToString();
                    CmbToolType.Text = Dt.Rows[0]["ToolType"].ToString();
                    if (Convert.ToString(Dt.Rows[0]["PurchaseDate"]) == "")
                    {
                        TxtPurchaseDate.Text = "";
                    }
                    else
                    {
                        TxtPurchaseDate.Text = Convert.ToDateTime(Dt.Rows[0]["PurchaseDate"]).ToString("dd/MM/yyyy");
                    }
                   // TxtPurchaseDate.Text = Dt.Rows[0]["PurchaseDate"].ToString();
                    TxtReGrindingQty.Text = Dt.Rows[0]["ReGrindingQty"].ToString();
                    TxtUOM.Text = Dt.Rows[0]["UOM"].ToString();
                    CmbStatus.Text = Dt.Rows[0]["Status"].ToString();
                    TxtReOrderLevel.Text = Dt.Rows[0]["ReOrderLevel"].ToString();
                    TxtRemarks.Text = Dt.Rows[0]["Remarks"].ToString();
                   }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (TbTool.SelectedTab.Text == "Edit")
                {
                    GrdTool.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();                   
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtSToolCode.ReadOnly = true;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdTool.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TextBox();
                        ComboClear();                       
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
                case "Code":
                    SW.SWComSearch("select distinct ItemCode,ItemName,SubGroup,UOM from Tbl_ItemHd where Substring(ItemCode,1,2)='TO'", "Code", "ItemCode", "ItemName", this, "where", "Tool Code", "Tool Name", "Asc", "SubGroup", "Group Code", "UOM", "UOM", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Filter":
                    SW.SWComSearch("select distinct ToolCode,ToolName,UOM,SerialNo from Tbl_ToolMaster", "Filter", "ToolCode", "ToolName", this, "", "Tool Code", "Tool Name", "Asc", "UOM", "UOM", "SerialNo", "Serial No", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Code":
                    TxtToolCode.Text = FrmView.listvar;
                    TxtToolName.Text = FrmView.ListSubVar;
                    TxtGroupCode.Text = FrmView.ListSubVar1;
                    TxtUOM.Text = FrmView.ListSubVar2;
                    break;

                case "Filter":
                    TxtSToolCode.Text = FrmView.listvar;
                    break;
            }
        }

        private void TxtToolCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {                   
                        Callsearch("Code");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                        FrmV.Show(this);  
                 }                    
                }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToolCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToolCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Code");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtToolCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Code");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtToolCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtSToolCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Filter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtSToolCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtSToolCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSToolCode.Text != "")
                {
                    GrdTool.Rows.Clear();
                    dt = BL.ToolMasterSelect("TextChanged", TxtSToolCode.Text,"");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdTool.Rows.Add();
                            GrdTool.Rows[i].Cells[0].Value = dt.Rows[i]["ToolCode"].ToString();
                            GrdTool.Rows[i].Cells[1].Value = dt.Rows[i]["ToolName"].ToString();
                            GrdTool.Rows[i].Cells[2].Value = dt.Rows[i]["UOM"].ToString();
                            GrdTool.Rows[i].Cells[3].Value = dt.Rows[i]["SerialNo"].ToString();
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
                   // SW.SetFunctionalrights("Warehouse", "UOM");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtToolCode.Focus();
                    TextBox();
                    Filter();
                    GrdSubTool.Rows.Clear();
                    DtData1.Rows.Clear();
                    ComboClear();                    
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
                TxtSToolCode.Clear();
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

        private void TxtSINo_Validated(object sender, EventArgs e)
            {
            try
            {
                if (TxtToolCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatDataTwo("Tbl_ToolMaster", "SerialNo",TxtSINo.Text,"ToolCode", TxtToolCode.Text) == false)
                        {
                            MessageBox.Show("This Tool Code And Serial No is Already Exist",SW.strCompanyName);
                            TxtSINo.Text = "";
                            TxtSINo.Focus();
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

        private void TxtPurchaseDate_TextChanged(object sender, EventArgs e)
        {
            if (TxtPurchaseDate.Text != "")
            {


                if (TxtPurchaseDate.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtPurchaseDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtPurchaseDate.Clear();
                        }
                    }               
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP3.Text != "")
                {
                    TxtPurchaseDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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

        private void CmbToolType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = (char)Keys.None;
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = (char)Keys.None;
        }

        private void TxtToolCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    SW.SWNumeric(TxtToolCost.Text, e);
            //    int ascii = Convert.ToInt16(e.KeyChar);
            //    if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
            //    {
            //        e.Handled = false;
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
                SW.FlexAllowNumeric(TxtToolCost, e);
        }

        private void TxtToolSize_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtToolSize.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
                }
                else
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

        private void TxtReGrindingQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtReGrindingQty, e);
        }

        private void FrmToolMaster_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void FrmToolMaster_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtToolLife_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtToolLife.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
                }
                else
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

        private void Filter()
        {
            if (BtnSubmit.Text == "&Submit" && StrAction == "Save")
            {               
                TxtSINo.ReadOnly = false;
                TxtToolCode.Enabled = true;               
            }
            else
            {
                TxtSINo.ReadOnly = false;
                TxtToolCode.Enabled = false;                
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtPurchaseDate_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtPurchaseDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtPurchaseDate);
                }
                else
                {
                    e.Handled = true;
                }
            }
            else
            {
                e.Handled = false;
            }
        }

        private void TxtPurchaseDate_Leave(object sender, EventArgs e)
        {
            //if (TxtPurchaseDate.Text != "")
            //{
            //    if (TxtPurchaseDate.TextLength < 10)
            //    {
            //        SW.IsDate(TxtPurchaseDate.Text);
            //        TxtPurchaseDate.Clear();
            //        TxtPurchaseDate.Focus();
            //    }
            //    else
            //    {
            //        if (SW.ValidateLeafYear(TxtPurchaseDate) == false)
            //        {
            //            if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
            //            {
            //                TxtPurchaseDate.Text = "";
            //                TxtPurchaseDate.Focus();
            //            }
            //        }
            //        else
            //        {
            //            MessageBox.Show("Invalid Date");

            //        }
            //    }
            //}
        }

        private void TxtReOrderLevel_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtToolLife.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
                }
                else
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
        public void DataTable_Tool()
        {
            try
            {
                int Inc = SW.SWGetMaxCode("Tbl_SubToolMaster", "SINO", "", "ToolCode", TxtToolCode.Text, "");
                ToolDataDel(DtData1);
                for (int i = 0; i < GrdSubTool.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["ToolCode"] = TxtToolCode.Text;
                    DRow1["ToolQuantity"] = TxtToolQty.Text;
                    DRow1["SubToolCode"] = Convert.ToString(GrdSubTool.Rows[i].Cells[1].Value);
                    DRow1["ToolValidity"] = Convert.ToString(GrdSubTool.Rows[i].Cells[2].Value);
                    if (i == 0)
                    {
                        DRow1["SINO"] = Convert.ToInt16(Inc + i);
                    }
                    else
                    {
                        DRow1["SINO"] = Convert.ToInt16(Inc + i);
                    }
                    DRow1["RowNo"] = Convert.ToInt16(GrdSubTool.CurrentCell.RowIndex + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ToolDataDel(DataTable DT1)
        {
            try
            {
                string VntSchNo;
                VntSchNo =TxtToolCode.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string toolCode =TxtToolCode.Text;
                        if ((DtData1.Rows[j - 1]["ToolCode"].ToString() == VntSchNo))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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


        private void BtnOkTool_Click(object sender, EventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdSubTool.CurrentRow.Cells[1].Value) != "")
                {
                    DataTable_Tool();
                    panel1.Visible = false;
                }
                else
                {
                    MessageBox.Show("Pls Check SubToolCode");
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelTool_Click(object sender, EventArgs e)
        {
            TxtSSToolCode.Text = "";
            TxtSToolName.Text = "";
            TxtToolQty.Text = "0.00";
            GrdSubTool.Rows.Clear();
            panel1.Visible = false;
        }

        private void TxtToolQty_Leave(object sender, EventArgs e)
        {
            CodeGen();
        }
        protected void CodeGen()
        {
            try
            {
                Double a = Convert.ToDouble(TxtToolQty.Text);
                GrdSubTool.Rows.Clear();
                //if (BtnSubmit.Text == "&Submit")
                //{
                for (int i = 0; i < a; i++)
                {
                        GrdSubTool.Rows.Add();
                        if (i == 0)
                        {
                            _intIncNo = SW.SWGetMaxCode("Tbl_SubToolMaster", "SINO", "","ToolCode",TxtToolCode.Text, "");
                            GrdSubTool.Rows[i].Cells[1].Value = TxtToolCode.Text + "-" + Convert.ToString(String.Format("{0:D1}", _intIncNo));
                            GrdSubTool.Rows[i].Cells[2].Value = TxtToolQty.Text;
                        }
                        else
                        {
                            _intIncNo = _intIncNo + 1;
                            GrdSubTool.Rows[i].Cells[1].Value = TxtToolCode.Text + "-" + Convert.ToString(String.Format("{0:D1}", _intIncNo));
                            GrdSubTool.Rows[i].Cells[2].Value = TxtToolQty.Text;
                        }
                     
                    }
                    SW.SWRowHeaderNo(GrdSubTool);
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
          }

        private void TxtToolQty_Validated(object sender, EventArgs e)
        {

        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSubTool.Checked == true)
            {
                panel1.Visible = true;
                TxtSSToolCode.Text = TxtToolCode.Text;
                TxtSToolName.Text = TxtToolName.Text;
            }
            else
            {
                panel1.Visible = false;
            }
        }


    }
}
