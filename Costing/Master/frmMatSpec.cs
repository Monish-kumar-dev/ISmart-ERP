using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using System.Diagnostics;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmMatSpec : Form
    {
        Blayer SW = new Blayer();
        SWOTCommon SC = new SWOTCommon();
        //public DataRow NewRow();
        String StrAction, StrErrorResult;
        public frmMatSpec()
        {
            InitializeComponent();
            FillGrid();
        }

        protected void FillGrid()
        {
            GrdMatSpec.Rows.Clear();
            DataTable Dt = new DataTable();
            DataTable InsertDt = new DataTable();
            Dt = SW.InsertMaterialSpecification("Select", InsertDt, "", "");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GrdMatSpec.Rows.Add();
                    GrdMatSpec.Rows[i].Cells[0].Value = Dt.Rows[i]["Description"].ToString();
                    GrdMatSpec.Rows[i].Cells[1].Value = Dt.Rows[i]["MaterialShape"].ToString();
                    GrdMatSpec.Rows[i].Cells[2].Value = Dt.Rows[i]["MaterialStandard"].ToString();
                    GrdMatSpec.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialGrade"].ToString();
                }
            }
            else
            {
                //SetInitialNewRowMaterial();
            }

        }

        private void frmMatSpec_Load(object sender, EventArgs e)
        {
            SC.SWGridColor(GrdMatSpec);
            SC.SetFunctionalrights("Costing", "Material Specification");
            StrAction = "Save";
            SC.SWFormButtonStatus(this, "Save");

        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CustItemMap":

                    break;
            }
        }

        private void GrdMatSpec_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SC.SWGridLastColRowGen(GrdMatSpec, 0, 13);
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SC.STRowDelete(GrdMatSpec);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdMatSpec.Rows.Insert(GrdMatSpec.CurrentRow.Index, DataGrid);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnSave_Click(object sender, EventArgs e)
        {


            try
            {
                if (btnSave.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SC.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                SW.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertMaterialSpecification(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertMaterialSpecification(StrFlagtype);
            }
        }

        private void InsertMaterialSpecification(String Type)
        {

            DataTable dtbank = new DataTable();
            DataTable dt = new DataTable();
            DataRow row = null;
            dtbank.Columns.Add(new DataColumn("SNo", typeof(int)));
            dtbank.Columns.Add(new DataColumn("Description", typeof(String)));
            dtbank.Columns.Add(new DataColumn("MaterialShape", typeof(String)));
            dtbank.Columns.Add(new DataColumn("MaterialStandard", typeof(String)));
            dtbank.Columns.Add(new DataColumn("MaterialGrade", typeof(String)));

            for (int i = 0; i < GrdMatSpec.Rows.Count; i++)
            {
                if (GrdMatSpec.Rows[i].Cells[0].Value != "" && GrdMatSpec.Rows[i].Cells[0].Value != null)
                {
                    row = dtbank.NewRow();
                    row["SNo"] = Convert.ToInt32(i + 1);
                    row["Description"] = GrdMatSpec.Rows[i].Cells[0].Value;
                    row["MaterialShape"] = GrdMatSpec.Rows[i].Cells[1].Value;
                    row["MaterialStandard"] = GrdMatSpec.Rows[i].Cells[2].Value;
                    row["MaterialGrade"] = GrdMatSpec.Rows[i].Cells[3].Value;
                    dtbank.Rows.Add(row);
                }
            }

            dt = SW.InsertMaterialSpecification(Type, dtbank, "", "");

            StrErrorResult = SW.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SC.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SC.SWCntrlsClear(this);
                SC.SetFunctionalrights("Costing", "Material Specification");
                StrAction = "Save";
               
                SC.SWFormButtonStatus(this, "Save");
                FillGrid();
                // AutoCostCenterCode();


            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void GrdMatSpec_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SC.SWRowHeaderNo(GrdMatSpec);
        }

        private void Refresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
        }

        private void Export_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void Process_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = SW.InsertMaterialSpecification("MatSpecProcess", dtL1, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i, 1] = dt.Rows[i - 1]["Description"].ToString();
                    c1FlexGrid1[i, 2] = dt.Rows[i - 1]["MaterialShape"].ToString();
                    c1FlexGrid1[i, 3] = dt.Rows[i - 1]["MaterialStandard"].ToString();
                    c1FlexGrid1[i, 4] = dt.Rows[i - 1]["MaterialGrade"].ToString();
                    j++;
                }
                SC.SWRowHeaderNocomp(c1FlexGrid1);
            }
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            SC.SetFunctionalrights("Costing", "Material Specification");
            StrAction = "Save";
        }

     
    }
}
