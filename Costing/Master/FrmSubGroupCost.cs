using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmSubGroupCost : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;

        public FrmSubGroupCost()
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

        private void FrmSubGroupCost_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSubGroup);
                SW.SWRowHeaderNo(GrdSubGroup);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SubGroupCode();
                FillGrid();
                txtSubname.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSubGroupCost_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSubGroupCost_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW1.FormClosing(e);
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "SubGroupMaster":
                    SW.SWComSearch("select distinct a.SubGroup_Code,a.SubGroup_Name,b.Fallsunder,b.MainGroup_code,b.MainGroup_name from Tbl_SubGroupCosting a, viwMainGroup b where a.MainGroup_code=b.MainGroup_code ", "SubGroupMaster", "SubGroup_Code", "SubGroup_Name", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                //case "SubGroupMaster":
                //    SW.SWComSearch("select distinct SubGroup_Code,SubGroup_Name from Tbl_SubGroup", "SubGroupMaster", "SubGroup_Code", "SubGroup_Name", this, "", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "MainGroup":
                    SW.SWComSearch("select distinct MainGroup_Code,MainGroup_Name,FallsUnder from viwMainGroup", "MainGroup", "MainGroup_Code", "MainGroup_Name", this, "", "MainGroup Code", "MainGroup Name", "Asc", "FallsUnder", "Falls Under", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SubGroupProcess":
                    SW.SWComSearch("select distinct a.SubGroup_Code,a.SubGroup_Name,b.Fallsunder,b.MainGroup_code,b.MainGroup_name from Tbl_SubGroupCosting a, viwMainGroup b where a.MainGroup_code=b.MainGroup_code ", "SubGroupProcess", "SubGroup_Code", "SubGroup_Name", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                //case "SubGroupProcess":
                //    SW.SWComSearch("select distinct SubGroup_Code,SubGroup_Name from Tbl_SubGroup", "SubGroupProcess", "SubGroup_Code", "SubGroup_Name", this, "", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SubGroupMaster":
                    TxtSSubGroupName.Text = FrmView.listvar;
                    break;
                case "MainGroup":
                    txtMaincode.Text = FrmView.listvar;
                    txtMainname.Text = FrmView.ListSubVar;
                    txtFallsunder.Text = FrmView.ListSubVar1;
                    break;

                case "SubGroupProcess":
                    txtSubGpCode.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "I";
                InsertSubGroupMaster(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "U";
                InsertSubGroupMaster(StrFlagtype);
            }
        }

        private void InsertSubGroupMaster(String Type)
        {
            dt.Rows.Clear();
            dt = BL.InsertSubGroup(Type, txtSubcode.Text, txtSubname.Text, txtMaincode.Text, txtMainname.Text, txtFallsunder.Text, 0, 0);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                SubGroupCode();
                BtnSubmit.Text = "&Submit";
                txtSubname.Focus();

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                if (txtSubname.Text == "")
                {
                    MessageBox.Show("Sub Group should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtSubname.Focus();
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

        private void BtnCancel_Click(object sender, EventArgs e)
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
                    StrAction = "Save";
                    FillGrid();
                    SubGroupCode();
                    txtSubcode.Focus();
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

        private void TxtSDepartmentCode_Leave(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSSubGroupName.Clear();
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

        private void FillGrid()
        {
            GrdSubGroup.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.InsertSubGroup("S", "", "", "", "", "", 1, 100);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSubGroup.Rows.Add();
                    GrdSubGroup.Rows[i].Cells[0].Value = dt.Rows[i]["SubGroup_Code"].ToString();
                    GrdSubGroup.Rows[i].Cells[1].Value = dt.Rows[i]["SubGroup_Name"].ToString();
                    GrdSubGroup.Rows[i].Cells[2].Value = dt.Rows[i]["MainGroup_Code"].ToString();
                    GrdSubGroup.Rows[i].Cells[3].Value = dt.Rows[i]["MainGroup_Name"].ToString();
                    GrdSubGroup.Rows[i].Cells[4].Value = dt.Rows[i]["FAllsUnder"].ToString();

                }
            }
        }


        private void TxtSSubGroupName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSubGroupName.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    DataTable dt = new DataTable();
                    dt = BL.InsertSubGroup("S1", TxtSSubGroupName.Text, "", "", "", "", 1, 100);
                    GrdSubGroup.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSubGroup.Rows.Add();
                            GrdSubGroup.Rows[i].Cells[0].Value = dt.Rows[i]["SubGroup_Code"].ToString();
                            GrdSubGroup.Rows[i].Cells[1].Value = dt.Rows[i]["SubGroup_Name"].ToString();
                            GrdSubGroup.Rows[i].Cells[2].Value = dt.Rows[i]["MainGroup_Code"].ToString();
                            GrdSubGroup.Rows[i].Cells[3].Value = dt.Rows[i]["MainGroup_Name"].ToString();
                            GrdSubGroup.Rows[i].Cells[4].Value = dt.Rows[i]["FAllsUnder"].ToString();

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

        private void TxtSSubGroupName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubGroupMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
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

        private void TxtSSubGroupName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSSubGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubGroupMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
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

        private void TxtSSubGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroupMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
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

        private void GrdSubGroup_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSubGroup.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSubGroup.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        txtSubcode.Text = Convert.ToString(GrdSubGroup.CurrentRow.Cells[0].Value);
                        txtSubname.Text = Convert.ToString(GrdSubGroup.CurrentRow.Cells[1].Value);
                        txtMaincode.Text = Convert.ToString(GrdSubGroup.CurrentRow.Cells[2].Value);
                        txtMainname.Text = Convert.ToString(GrdSubGroup.CurrentRow.Cells[3].Value);
                        txtFallsunder.Text = Convert.ToString(GrdSubGroup.CurrentRow.Cells[4].Value);
                        TblCtrlPrdFamilyMaster.SelectedTab = Add;
                        txtSubname.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSubGroup.CurrentCell.ColumnIndex == 6)
                    {

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.InsertSubGroup("D", Convert.ToString(GrdSubGroup.CurrentRow.Cells[0].Value), "", "", "", "", 0, 0);
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            FillGrid();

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

        private void GrdSubGroup_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSubGroup);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubGroup_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSubGroup);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSubGroupCost_Activated(object sender, EventArgs e)
        {
            try
            {


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMaincode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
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

        private void txtMaincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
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

        private void txtMaincode_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void txtSearch_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtMaincode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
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

        private void SubGroupCode()
        {
            if (txtSubcode.Text == "")
            {
                DataTable Dtbank = new DataTable();
                Dtbank = BL.InsertSubGroup("CodeGen", txtSubcode.Text, txtSubname.Text, txtMaincode.Text, txtFallsunder.Text, "", 0, 0);
                if (Dtbank.Rows.Count > 0)
                {
                    if (Dtbank.Rows[0][0].ToString() != "")
                    {
                        int BomNo = Convert.ToInt32(Dtbank.Rows[0][0].ToString()) + 1;
                        txtSubcode.Text = "S" + BomNo.ToString("D4");
                    }
                    else
                    {
                        txtSubcode.Text = "S0001";
                    }
                }
                else
                {
                    txtSubcode.Text = "S0001";
                }
            }

        }

        private void txtMainname_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(txtMainname, e);
            SW1.charValidate(txtMainname, e);
            //e.Handled = true;
        }

        private void txtFallsunder_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(txtFallsunder, e);
            SW1.charValidate(txtFallsunder, e);
            //e.Handled = true;
        }

        private void txtSubname_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(txtSubname, e);
            SW1.charValidate(txtSubname, e);
                    //e.Handled = false;
        }

        private void txtSubcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = false;
        }

        private void txtMaincode_TextChanged(object sender, EventArgs e)
        {

        }

        private void lblpartno_Click(object sender, EventArgs e)
        {

        }

        private void txtSubGpCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SubGroupProcess");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
            FrmV.ShowDialog(this);
        }

        private void txtSubGpCode_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void txtSubGpCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubGroupProcess");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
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

        private void txtSubGpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubGroupProcess");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubGroupCost");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtSubGpCode_Leave(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRSubGrp.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;

            dt = BL.InsertSubGroup("SubGroupProcess", txtSubGpCode.Text, "", "", "", "", 1, 2);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRSubGrp.Rows.Add();
                    GrdRSubGrp[i, 1] = dt.Rows[i - 1]["SubGroup_code"].ToString();
                    GrdRSubGrp[i, 2] = dt.Rows[i - 1]["SubGroup_name"].ToString();
                    GrdRSubGrp[i, 3] = dt.Rows[i - 1]["MainGroup_code"].ToString();
                    GrdRSubGrp[i, 4] = dt.Rows[i - 1]["MainGroup_name"].ToString();
                    GrdRSubGrp[i, 5] = dt.Rows[i - 1]["FallsUnder"].ToString();

                    j++;
                }
                SW.SWRowHeaderNocomp(GrdRSubGrp);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRSubGrp.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtSubGpCode.Clear();
            GrdRSubGrp.Rows.Count = 1;
        }

     

    }
}
