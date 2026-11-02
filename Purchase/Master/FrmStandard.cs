using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;

namespace SWOT_MFG
{
    public partial class FrmStandard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, TmpInc;


        DataTable dt = new DataTable();
        public FrmStandard()
        {
            InitializeComponent();
            FillGrid();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtStdCode.Text = "";
            TxtStdName.Text = "";
            BtnSubmit.Text = "&Submit";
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
                if (TxtStdCode.Text == "")
                {
                    MessageBox.Show("Standard Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtStdCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.ChkReverseData("This Standard Code", "Tbl_ItemHd", "Standard", TxtStdCode.Text, "", "", "Item Details"))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                InsertStandard(StrAction);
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

        private void InsertStandard(string StrFlagtype)
        {
            dt = BL.StandardMaster(TxtStdCode.Text, TxtStdName.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), StrFlagtype, TxtDensity.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Department");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //*****//
                BtnSubmit.Text = "&Submit";
                FillGrid();
                TxtStdCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdDeprtment.Rows.Clear();
            DataTable dt1 = null;
            dt1 = BL.StandardMaster(TxtStdCode.Text, TxtStdName.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "Select","");
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    GrdDeprtment.Rows.Add();
                    GrdDeprtment.Rows[i].Cells[0].Value = dt1.Rows[i]["StandardCode"].ToString();
                    GrdDeprtment.Rows[i].Cells[1].Value = dt1.Rows[i]["StandardName"].ToString();
                    GrdDeprtment.Rows[i].Cells[2].Value = dt1.Rows[i]["Density"].ToString();
                }
            }
            SW.SWGridColor(GrdDeprtment);
            SW.SWRowHeaderNo(GrdDeprtment);
        }

        private void GrdDeprtment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdDeprtment.CurrentCell.ColumnIndex == 3)
                    {
                        TxtStdCode.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value);
                        TxtStdName.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[1].Value);
                        TxtDensity.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[2].Value);
                        BtnSubmit.Text = "Update";
                    }
                    else if (GrdDeprtment.CurrentCell.ColumnIndex == 4)
                    {
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Standard Code", "Tbl_ItemHd", "Standard", TxtStdCode.Text, "", "", "Item Details"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable dt1 = null;
                                dt1 = BL.StandardMaster(GrdDeprtment.CurrentRow.Cells[0].Value.ToString(), TxtStdName.Text, SWOT_MFG.MdlAuto.StrUserName,
                                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "Delete","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(dt1);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    //*****//
                                }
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Standard":
                    SW.SWComSearch("select distinct StandardCode,StandardName from Tbl_StandardMaster", "Standard", "StandardCode", "StandardName", this, "", "Standard Code", "Standard Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Standard":
                    TxtSDepartmentCode.Text = FrmView.listvar;

                    break;
            }
        }

        private void TxtSDepartmentCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Standard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Standard");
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

        private void TxtSDepartmentCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Standard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Standard");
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

        private void TxtSDepartmentCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Standard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Standard");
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

        private void button1_Click(object sender, EventArgs e)
        {
            if (TxtSDepartmentCode.Text != "")
            {
                DataTable dt1 = null;
                dt1 = BL.StandardMaster(TxtSDepartmentCode.Text, TxtStdName.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "S1","");
                if (dt1.Rows.Count > 0)
                {
                    GrdDeprtment.Rows.Clear();
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        GrdDeprtment.Rows.Add();
                        GrdDeprtment.Rows[i].Cells[0].Value = dt1.Rows[i]["StandardCode"].ToString();
                        GrdDeprtment.Rows[i].Cells[1].Value = dt1.Rows[i]["StandardName"].ToString();
                        GrdDeprtment.Rows[i].Cells[2].Value = dt1.Rows[i]["Density"].ToString();
                    }
                }
                SW.SWGridColor(GrdDeprtment);
                SW.SWRowHeaderNo(GrdDeprtment);
            }
            else
                MessageBox.Show("Please Select Any Standard Code to Search..");
        }

        private void TxtStdCode_TextChanged(object sender, EventArgs e)
        {
            if (SW.ChkRepeatData("Tbl_StandardMaster", "StandardCode", TxtStdCode.Text) == false)
            {
                TxtStdCode.Text = "";
                TxtStdCode.Focus();
            }
        }

        private void TxtStdName_TextChanged(object sender, EventArgs e)
        {
            if (SW.ChkRepeatData("Tbl_StandardMaster", "StandardName", TxtStdName.Text) == false)
            {
                TxtStdName.Text = "";
                TxtStdName.Focus();
            }
        }

        private void TxtSDepartmentCode_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSDepartmentCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtDensity_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtDensity, e);
        }
    }
}
