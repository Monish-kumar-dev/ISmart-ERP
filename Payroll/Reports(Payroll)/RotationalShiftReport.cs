using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class RotationalShiftReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable SelectData=new DataTable();
        public RotationalShiftReport()
        {
            InitializeComponent();
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();
                DataTable dt1 = new DataTable();
                string From = "", To = "";
                dt = BL.RotationalShift("", "", TxtFrom.Text, TxtTo.Text, "", "", "", "select1");

                int rowcount = dt.Rows.Count;
                GrdSummary.Rows = 2;
                GrdSummary.Col = 0;
                GrdSummary.Cols = rowcount + 3;
                GrdSummary.WordWrap = true;
                GrdSummary[1, 0] = "S.No";
                GrdSummary[1, 1] = "Employee Code";
                GrdSummary[1, 2] = "Employee Name";

                if (dt.Rows.Count > 0)
                {
                    int r = 3;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary[1, r] = Convert.ToDateTime(dt.Rows[i]["StartDate"]).ToString("dd/MM/yyyy");
                        GrdSummary[0, r] = "Rotational Shift (Between Dates)";
                        GrdSummary.set_ColWidth(r, 100);
                        r = r + 1;
                    }
                }
                dt = BL.RotationalShift("", "", TxtFrom.Text, TxtTo.Text, TxtDeptCode.Text, TxtDeptCode.Text, "", "Select");
                dt1 = BL.RotationalShift("", "", TxtFrom.Text, TxtTo.Text, TxtDeptCode.Text, TxtDeptCode.Text, "", "BtnProcess");
                if (dt1.Rows.Count > 0)
                {
                    GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GrdSummary.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                    GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                    GrdSummary.AllowFreezing = AllowFreezingEnum.Both;

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary.Rows = GrdSummary.Rows + 1;
                      //  GrdSummary[GrdSummary.Rows - 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        String EmployeeCode = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdSummary[GrdSummary.Rows - 1, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        GrdSummary[GrdSummary.Rows - 1, 2] = dt.Rows[i]["EmployeeName"];
                        for (int j = 3; j < GrdSummary.Cols; j++)
                        {
                            //var Results1 = from row in dt1.AsEnumerable()
                            //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1])) && (row.Field<string>("ProcessDate") == Convert.ToString(GrdSummary[1, j])))
                            //               select row;

                            var Results1 = from row in dt1.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == EmployeeCode) && (row.Field<string>("ProcessDate") == Convert.ToString(GrdSummary[1, j])))
                                           select row;

                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            //  SelectData = BL.RotationalShift(Convert.ToString(GrdSummary[i, 1]), "", "", "", Convert.ToString(GrdSummary[1, j]), "", "", "BtnProcess");
                            if (Found1.Rows.Count > 0)
                            {
                                GrdSummary[GrdSummary.Rows - 1, j] = Found1.Rows[0]["ShiftName"].ToString();
                            }
                            else
                            {
                                GrdSummary[GrdSummary.Rows - 1, j] = "";
                            }
                        }
                    }
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    for (int i = 1; i < GrdSummary.Cols; i++)
                    {
                        cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                        cc1.TextAlign = TextAlignEnum.CenterCenter;
                        GrdSummary.SetCellStyle(0, i, cc1);
                    }



                    SWRowHeaderNocomp(GrdSummary);
                }

                GrdSummary.set_MergeRow(0, true);

                GrdSummary.AutoSizeCols();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void SWRowHeaderNocomp(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 0; y < gv.Rows.Count - 2; y++)
                {
                    gv[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void RotationalShiftReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SW.SetFunctionalrights("Supplier Spend", "Purchase Index");
                   // StrAction = "Save";
                    //SW.SWFormButtonStatus(this, "Save");
                    Environment.Exit(0);
                }
                e.Cancel = true;
              //  BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RotationalShiftReport_Load(object sender, EventArgs e)
        {
            DTP1.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            dateTimePicker1.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);

        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Rotational":
                    SW.SWComSearch("select DepartmentCode,DepartmentName  from Tbl_DepartmentMaster", "Rotational", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Rotational":
                    TxtDeptCode.Text = FrmView.listvar;
                    TxtDeptName.Text = FrmView.ListSubVar;
                   break;
            }
        }
        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
           Callsearch("Rotational");
           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftReport");
           FrmV.ShowDialog(this);
            
        }

        private void TxtDeptCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtDeptCode_KeyDown(object sender, KeyEventArgs e)
        {
             int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Rotational");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftReport");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            
        }

        private void TxtDeptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Rotational");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShiftReport");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            
        }

        private void TxtDeptCode_Leave(object sender, EventArgs e)
        {
            
                LblF11.Visible = false;

            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtFrom.Clear();
            //txtSuppName.Clear();
            TxtTo.Clear();
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            GrdSummary.Rows = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

       
    }
}
