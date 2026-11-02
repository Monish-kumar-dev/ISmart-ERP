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
    public partial class frmCostHead : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable Dt1 = new DataTable();


        public frmCostHead()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            //TxtYear.Text = DateTime.Now.Year.ToString();
            if (CmbMon.Text != "")
            {
                Fillgrid();
            }
        }

        private void Fillgrid()
        {
            GrdCostHead.Rows.Clear();
            DataTable Dtbank = new DataTable();
            if (chkAssign.Checked == false)
            {
                Dtbank = BL.UploadProduct2("Select", new DataTable(), "", CmbMon.Text, TxtYear.Text);
            }
            else
            {
                Dtbank = BL.UploadProduct2("SelectAssigned", new DataTable(), "", CmbMon.Text, TxtYear.Text);
            }
            if (Dtbank.Rows.Count > 0)
            {
                for (int i = 0; i < Dtbank.Rows.Count; i++)
                {

                    GrdCostHead.Rows.Add();
                    GrdCostHead.Rows[i].Cells[0].Value = Dtbank.Rows[i]["Slno"].ToString();
                    GrdCostHead.Rows[i].Cells[1].Value = Convert.ToDateTime(Dtbank.Rows[i]["sldate"]).ToString("dd/MM/yyyy");
                    GrdCostHead.Rows[i].Cells[2].Value = Dtbank.Rows[i]["PartyCode"].ToString();
                    GrdCostHead.Rows[i].Cells[3].Value = Dtbank.Rows[i]["PartyName"].ToString();
                    GrdCostHead.Rows[i].Cells[4].Value = Dtbank.Rows[i]["Billno"].ToString();
                    GrdCostHead.Rows[i].Cells[5].Value = Convert.ToDateTime(Dtbank.Rows[i]["Billdate"]).ToString("dd/MM/yyyy");
                    GrdCostHead.Rows[i].Cells[6].Value = Dtbank.Rows[i]["ItemCode"].ToString();
                    //GrdCostHead.Rows[i].Cells[7].Value = Dtbank.Rows[i]["Matname"].ToString();
                    GrdCostHead.Rows[i].Cells[7].Value = Dtbank.Rows[i]["UOM"].ToString();
                    //GrdCostHead.Rows[i].Cells[8].Value = Dtbank.Rows[i]["UOM"].ToString();
                    GrdCostHead.Rows[i].Cells[9].Value = Dtbank.Rows[i]["Qty"].ToString();
                    GrdCostHead.Rows[i].Cells[10].Value = Dtbank.Rows[i]["UnitRate"].ToString();
                    GrdCostHead.Rows[i].Cells[11].Value = Dtbank.Rows[i]["TotalCost"].ToString();
                    if (chkAssign.Checked == true)
                    {
                        GrdCostHead.Rows[i].Cells[12].Value = Dtbank.Rows[i]["CostingHeadCode"].ToString();
                        GrdCostHead.Rows[i].Cells[13].Value = SW.SWGet_Name("Subgroup_name", "Tbl_SubGroupCosting", "Subgroup_code", Dtbank.Rows[i]["CostingHeadCode"].ToString());
                        GrdCostHead.Rows[i].Cells[14].Value = Dtbank.Rows[i]["DepartmentCode"].ToString();
                        GrdCostHead.Rows[i].Cells[15].Value = SW.SWGet_Name("DepartmentName", "Tbl_Department", "DepartmentCode", Dtbank.Rows[i]["DepartmentCode"].ToString());
                    }

                }
                SW.SWRowHeaderNo(GrdCostHead);
            }
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Do you want to Save  the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                string ErrorResult = "";
                DataTable dtSaveA = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow = null;
                dtSaveA.Columns.Add(new DataColumn("Slno", typeof(string)));
                dtSaveA.Columns.Add(new DataColumn("PartyCode", typeof(string)));
                dtSaveA.Columns.Add(new DataColumn("Billno", typeof(string)));
                dtSaveA.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                dtSaveA.Columns.Add(new DataColumn("Acc_code", typeof(string)));
                dtSaveA.Columns.Add(new DataColumn("DeptCode", typeof(string)));

                for (int i = 0; i < GrdCostHead.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdCostHead.Rows[i].Cells[12].Value) != "")
                    {
                        DRow = dtSaveA.NewRow();
                        DRow["Slno"] = Convert.ToString(GrdCostHead.Rows[i].Cells[0].Value);
                        DRow["PartyCode"] = Convert.ToString(GrdCostHead.Rows[i].Cells[2].Value);
                        DRow["Billno"] = Convert.ToString(GrdCostHead.Rows[i].Cells[4].Value);
                        DRow["ItemCode"] = Convert.ToString(GrdCostHead.Rows[i].Cells[6].Value);
                        DRow["Acc_code"] = Convert.ToString(GrdCostHead.Rows[i].Cells[12].Value);
                        DRow["DeptCode"] = Convert.ToString(GrdCostHead.Rows[i].Cells[14].Value);

                        dtSaveA.Rows.Add(DRow);
                        DtAllocate = dtSaveA;
                    }
                }
                DataTable Dtbank = new DataTable();
                Dtbank = BL.UploadProduct2("Update", DtAllocate, "", CmbMon.Text, TxtYear.Text);
                ErrorResult = BL.checkErrorinDatatable(Dtbank);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("" + Dtbank.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                chkAssign.Checked = false;
                Fillgrid();
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    CmbMon.SelectedIndex = -1;
                    TxtYear.Clear();
                    GrdCostHead.Rows.Clear();
                    TxtYear.Text = DateTime.Now.Year.ToString();
                    chkAssign.Checked = false;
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "CostHead":
                        SW.SWComSearch("Select Subgroup_code ,Subgroup_name  from  Tbl_SubGroupCosting where 1=1 ", "CostHead", "Subgroup_code", "Subgroup_name", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Department":
                        SW.SWComSearch("Select DepartmentCode ,DepartmentName from  tbl_DepartmentMaster  where 1=1 ", "Department", "DepartmentCode", "DepartmentName", this, "where", "Department Code", "Department Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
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

                    case "CostHead":
                        int RowCount = GrdCostHead.RowCount;
                        if ((GrdCostHead.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdCostHead.RowCount;
                            GrdCostHead.Rows.Add();
                            GrdCostHead.Rows[RowCount - 1].Cells[12].Value = FrmView.listvar;
                            GrdCostHead.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar;
                        }
                        else
                        {
                            GrdCostHead.CurrentRow.Cells[12].Value = FrmView.listvar;
                            GrdCostHead.CurrentRow.Cells[13].Value = FrmView.ListSubVar;
                            GrdCostHead.CurrentCell = GrdCostHead.CurrentRow.Cells[15];

                        }
                        break;
                    case "Department":
                        int RowCount1 = GrdCostHead.RowCount;
                        if ((GrdCostHead.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            RowCount1 = GrdCostHead.RowCount;
                            GrdCostHead.Rows.Add();
                            GrdCostHead.Rows[RowCount1 - 1].Cells[14].Value = FrmView.listvar;
                            GrdCostHead.Rows[RowCount1 - 1].Cells[15].Value = FrmView.ListSubVar;
                        }
                        else
                        {
                            GrdCostHead.CurrentRow.Cells[14].Value = FrmView.listvar;
                            GrdCostHead.CurrentRow.Cells[15].Value = FrmView.ListSubVar;
                            GrdCostHead.CurrentCell = GrdCostHead.CurrentRow.Cells[7];
                        }
                        break;



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void GrdCostHead_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdCostHead_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdCostHead_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdCostHead.CurrentCell.ColumnIndex == 13)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CostHead");
                    FrmView FrmV = new FrmView(this, "Costhed");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            else if (GrdCostHead.CurrentCell.ColumnIndex == 15)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    FrmView FrmV = new FrmView(this, "Costhed");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void GrdCostHead_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdCostHead.CurrentCell.ColumnIndex == 13)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostHead");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Costhed");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else if (GrdCostHead.CurrentCell.ColumnIndex == 15)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Costhed");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void GrdCostHead_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdCostHead.CurrentCell.ColumnIndex == 13)
            {
                Callsearch("CostHead");
                FrmView FrmV = new FrmView(this, "Costhed");
                FrmV.Show(this);
            }
            else if (GrdCostHead.CurrentCell.ColumnIndex == 15)
            {
                Callsearch("Department");
                FrmView FrmV = new FrmView(this, "Costhed");
                FrmV.Show(this);
            }
        }

        private void frmCostHead_Load(object sender, EventArgs e)
        {
            SW.SWGridColor(GrdCostHead);
            TxtYear.Text = DateTime.Now.Year.ToString();
        }

        private void GrdCostHead_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

    }
}
