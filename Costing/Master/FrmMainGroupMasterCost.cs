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
    public partial class FrmMainGroupMasterCost : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        public FrmMainGroupMasterCost()
        {
            InitializeComponent();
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
        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void FrmMainGroupMaster_Load(object sender, EventArgs e)
        {
            CodeGen();
            FillGrid();
            SW.SWGridColor(GrdEditGroup);
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdEditGroup_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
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
                //if (CmbFallunder.Text == "Select")
                //{
                //    MessageBox.Show("Please Select Fallsunder", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    CmbFallunder.Focus();
                //    return;
                //}
                //if (CmbAccount.Text == "Select")
                //{
                //    MessageBox.Show("Please Select Account Nature", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    CmbAccount.Focus();
                //    return;
                //}

                if (SW.ValidateForm(this))
                {
                    //if (SW.SWGridValidate(GrdWork))
                    //{
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            CodeGen();

                        }
                    //}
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
        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    BtnSubmit.Text = "&Submit";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    TxtGroupName.Text = "";
                    CmbAccount.SelectedIndex = -1;
                    CmbFallunder.SelectedIndex = -1;
                    CodeGen();
                    TxtGroupCode.Focus();
                    StrAction = "Save";

                    
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            //SW.SWCntrlsClear(this);
            //CmbAccount.SelectedIndex = -1;
            //CmbFallunder.SelectedIndex = -1;
            //StrAction = "Save";
            //CodeGen();
        }
        private void InsertWorkCenter(String Type)
        {


            DataTable AllocateTbl = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtInsert = new DataTable();

          
            if (BtnSubmit.Text == "&Submit")
            {
                DtInsert = BL.InsertMainGroupCode("I", TxtGroupCode.Text, TxtGroupName.Text, CmbFallunder.Text, CmbAccount.Text,"", 1, 1);
                        
            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.InsertMainGroupCode("U", TxtGroupCode.Text, TxtGroupName.Text, CmbFallunder.Text, CmbAccount.Text, "", 1, 1);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                CodeGen();
                SW.SWFormButtonStatus(this, "Save");
                CmbAccount.SelectedIndex = -1;
                CmbFallunder.SelectedIndex = -1;
               
              
                BtnSubmit.Enabled = true;
            }
        }

        private void TblCtrlPrdFamilyMaster_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlPrdFamilyMaster.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
               
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    CodeGen();
                
                    //  SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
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

        private void txtEGroup_VisibleChanged(object sender, EventArgs e)
        {

        }

        private void txtEGroup_TextChanged(object sender, EventArgs e)
        {
            if (txtEGroup.Text != "")
            {
                //string[] GrpCode = txtEGroup.Text.Split('-');
                //txtEGroup.Text = GrpCode[0].Trim();
                //DataSet Ds = new DataSet();
                DataTable ds = new DataTable();
                GrdEditGroup.Rows.Clear();
                // Ds = BL.SelectSearch("", "WorkCenter", txtEGroup.Text);
                //string ErrorReport = BL.checkErrorinDatatable(Ds.Tables[0]);
                //if (ErrorReport == "No Error")
                //{
                //    if (dt.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < dt.Rows.Count; i++)
                //        {
                //        GrdEWork.Rows.Add();
                //        GrdEWork.Rows[i].Cells[0].Value = dt.Rows[i]["WorkCenterCode"].ToString();
                //        GrdEWork.Rows[i].Cells[1].Value = dt.Rows[i]["WorkCenterName"].ToString();
                //        GrdEWork.Rows[i].Cells[2].Value = dt.Rows[i]["BatchQty"].ToString();
                //    }
                //        }
                //        SW.SWRowHeaderNo(GrdEWork);
                //    }
                DataTable Selectdt = new DataTable();
              
                ds = BL.InsertMainGroupCode("S1", txtEGroup.Text,"","", "", "", 1, 1);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdEditGroup.Rows.Add();
                        GrdEditGroup.Rows[i].Cells[0].Value = ds.Rows[i]["MainGroup_code"].ToString();
                        GrdEditGroup.Rows[i].Cells[1].Value = ds.Rows[i]["MainGroup_name"].ToString();
                        GrdEditGroup.Rows[i].Cells[2].Value = ds.Rows[i]["Fallsunder"].ToString();
                        GrdEditGroup.Rows[i].Cells[3].Value = ds.Rows[i]["AccountNature"].ToString();
                        
                    }
                    SW.SWRowHeaderNo(GrdEditGroup);
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EditGroup":
                        SW.SWComSearch("select MainGroup_code,MainGroup_name,Fallsunder,AccountNature  from Tbl_MainGroup1 where 1=1 ", "EditGroup", "MainGroup_code", "MainGroup_name", this, "where", "MainGroup Code", "MainGroup Name", "Desc", "Fallsunder", "Falls under", "AccountNature", "Account Nature", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "GroupRpt":
                        SW.SWComSearch("select MainGroup_code,MainGroup_name,Fallsunder,AccountNature  from Tbl_MainGroup1 where 1=1 ", "GroupRpt", "MainGroup_code", "MainGroup_name", this, "where", "MainGroup Code", "MainGroup Name", "Desc", "Fallsunder", "Falls under", "AccountNature", "Account Nature", "", "", "", "", "", "", "", 0, "");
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
                        txtEGroup.Text = FrmView.listvar;
                        break;
                    case "GroupRpt":
                        txtGrpCodeSrch.Text = FrmView.listvar;
                        break;
                        
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void txtEGroup_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup");
            FrmView FrmV = new FrmView(this, "MainGroup");
            FrmV.Show(this);
        }

        private void txtEGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MainGroup");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void txtEGroup_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroup");
                FrmView FrmV = new FrmView(this, "MainGroup");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
            txtEGroup.Clear();
        }

        private void GrdEditGroup_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value) != "" )
                {
                    if (GrdEditGroup.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmCaliEntry_Activated("", e);
                        StrAction = "Update";

                        BtnSubmit.Text = "&Update";
                        TxtGroupCode.Text = Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value);
                        TxtGroupName.Text = Convert.ToString(GrdEditGroup.CurrentRow.Cells[1].Value);
                        CmbFallunder.Text = Convert.ToString(GrdEditGroup.CurrentRow.Cells[2].Value);
                        CmbAccount.Text = Convert.ToString(GrdEditGroup.CurrentRow.Cells[3].Value);
                        //DisplayDtTable(Convert.ToString(GrdEWork.CurrentRow.Cells[0].Value), "SelectDt");
                        TblCtrlPrdFamilyMaster.SelectedTab = Add;
                        TxtGroupCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");    
                        CodeGen();

                    }
                    else if (GrdEditGroup.CurrentCell.ColumnIndex == 5)
                    {

                        StrAction = "Delete";
                        //TxtRevNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            DeleteDtData = BL.InsertMainGroupCode("D", Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value), "", "", "", "", 1, 1);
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
        private void FillGrid()
        {
            DataTable db = new DataTable();
            GrdEditGroup.Rows.Clear();
            dt = BL.InsertMainGroupCode("S", "", "", "", "", "", 1, 1);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdEditGroup.Rows.Add();
                    GrdEditGroup.Rows[i].Cells[0].Value = dt.Rows[i]["MainGroup_code"].ToString();
                    GrdEditGroup.Rows[i].Cells[1].Value = dt.Rows[i]["MainGroup_name"].ToString();
                    GrdEditGroup.Rows[i].Cells[2].Value = dt.Rows[i]["Fallsunder"].ToString();
                    GrdEditGroup.Rows[i].Cells[3].Value = dt.Rows[i]["AccountNature"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditGroup);
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {

                DataTable Dtbank = new DataTable();

                Dtbank = BL.InsertMainGroupCode("CodeGen", TxtGroupCode.Text, TxtGroupName.Text,CmbFallunder.Text,CmbAccount.Text, "", 1, 1);
                if (Dtbank.Rows.Count > 0)
                {
                    if (Dtbank.Rows[0][0].ToString() != "")
                    {
                        int BomNo = Convert.ToInt32(Dtbank.Rows[0][0].ToString()) + 1;
                        TxtGroupCode.Text = "M" + BomNo.ToString("D4");
                    }
                    else
                    {
                        TxtGroupCode.Text = "M0001";
                    }
                }
                else
                {
                    TxtGroupCode.Text = "M0001";
                }

            }

        }

        private void CmbFallunder_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void FrmMainGroupMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

        private void TxtGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(TxtGroupCode, e);
            SW1.charValidate(TxtGroupCode, e);
        }

        private void TxtGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(TxtGroupName, e);
            SW1.charValidate(TxtGroupName, e);
        }

        private void txtGrpCodeSrch_Enter(object sender, EventArgs e)
        {
            Help.Visible = true;
        }

        private void txtGrpCodeSrch_Leave(object sender, EventArgs e)
        {
            Help.Visible = false;
        }

        private void txtGrpCodeSrch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("GroupRpt");
            FrmView FrmV = new FrmView(this, "MainGroup");
            FrmV.Show(this);
        }

        private void txtGrpCodeSrch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("GroupRpt");
                FrmView FrmV = new FrmView(this, "MainGroup");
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
                Callsearch("GroupRpt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MainGroup");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRCustomer.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;

            dt = BL.InsertMainGroupCode("MainGroupRpt", txtGrpCodeSrch.Text, TxtGroupName.Text, CmbFallunder.Text, CmbAccount.Text, "", 1, 1);

            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRCustomer.Rows.Add();
                    GrdRCustomer[i, 1] = dt.Rows[i - 1]["MainGroup_code"].ToString();
                    GrdRCustomer[i, 2] = dt.Rows[i - 1]["MainGroup_name"].ToString();
                    GrdRCustomer[i, 3] = dt.Rows[i - 1]["fallsunder"].ToString();
                    GrdRCustomer[i, 4] = dt.Rows[i - 1]["AccountNature"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(GrdRCustomer);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRCustomer.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtGrpCodeSrch.Clear();
            GrdRCustomer.Rows.Count = 1;
        }

        private void txtEGroup_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void txtEGroup_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

    }
}
