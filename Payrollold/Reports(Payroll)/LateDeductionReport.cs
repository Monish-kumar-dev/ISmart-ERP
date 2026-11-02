using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class LateDeductionReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        string StrAction = "";
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        public LateDeductionReport()
        {
            InitializeComponent();
        }

        private void LateDeductionReport_Load(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (SW.ValidateForm(this))
            {
               // GrdLateDeduction.Rows = 1;
                //GrdLateDeduction.Cols = 20;
                //GrdLateDeduction[0, 0] = "SL No";
                //GrdLateDeduction[0, 1] = "Location";
                //GrdLateDeduction[0, 2] = "Employee Code";
                //GrdLateDeduction[0, 3] = "Employee Name";
                //GrdLateDeduction[0, 4] = "Employee Type";
                //GrdLateDeduction[0, 5] = "Working Status";
                //GrdLateDeduction[0, 6] = "Department";
                //GrdLateDeduction[0, 7] = "Date";
                //GrdLateDeduction[0, 8] = "OT Estimate";
                //GrdLateDeduction[0, 9] = "In Time";
                //GrdLateDeduction[0, 10] = "Out Time";
                //GrdLateDeduction[0, 11] = "Working Hours";
                //GrdLateDeduction[0, 12] = "Actual OT";
                //GrdLateDeduction[0, 13] = "Allotted OT Hrs";

                //GrdLateDeduction.Rows.Count = 1;
                if (TxtEmpCode.Text == "" || TxtEmpCode.Text == null)
                {
                    DtDatas = BL.LateDeduction(TxtFrom.Text, TxtTo.Text, TxtEmpCode.Text, TxtEmpName.Text, "SelectLate");
                }
                else
                {
                    DtDatas = BL.LateDeduction(TxtFrom.Text, TxtTo.Text, TxtEmpCode.Text, TxtEmpName.Text, "SelectLate1");
                }
                if (DtDatas.Rows.Count > 0)
                {
                    GrdLateDeduction.DataSource = DtDatas;

                    for (int i = 1; i < GrdLateDeduction.Rows.Count; i++)
                    {

                        int a = Convert.ToInt16(GrdLateDeduction[i, 8]);
                        string b = Convert.ToString(GrdLateDeduction[i, 12]);
                        if (a >= 3 && b == "")
                        {

                            C1.Win.C1FlexGrid.CellStyle cc = this.GrdLateDeduction.Styles.Add("ColumnColor");
                            cc.BackColor = Color.Red;
                            this.GrdLateDeduction.Rows[i].Style = this.GrdLateDeduction.Styles["ColumnColor"];
                        }
                    }
                    SWRowHeaderNocompNew(GrdLateDeduction);


                }
                //if (DtDatas.Rows.Count > 0)
                //{
                //    for (int i = 0; i < DtDatas.Rows.Count; i++)
                //    {
                //        GrdLateDeduction.Rows.Add();
                //        GrdLateDeduction[i + 1, 1] = Convert.ToDateTime(DtDatas.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");

                //        GrdLateDeduction[i + 1, 2] = DtDatas.Rows[i]["EmployeeCode"].ToString();
                //        GrdLateDeduction[i + 1, 3] = DtDatas.Rows[i]["EmployeeName"].ToString();
                //        GrdLateDeduction[i + 1, 4] = DtDatas.Rows[i]["FirstInTime"].ToString();
                //        GrdLateDeduction[i + 1, 5] = DtDatas.Rows[i]["LastOutTime"].ToString();
                //        GrdLateDeduction[i + 1, 6] = DtDatas.Rows[i]["WorkingHours"].ToString();
                //        GrdLateDeduction[i + 1, 7] = DtDatas.Rows[i]["shiftCode"].ToString();
                //        GrdLateDeduction[i + 1, 8] = DtDatas.Rows[i]["LateCount"].ToString();
                //        GrdLateDeduction[i + 1, 9] = DtDatas.Rows[i]["LateMinute"].ToString();
                //        GrdLateDeduction[i + 1, 10] = DtDatas.Rows[i]["OTHours"].ToString();
                //        GrdLateDeduction[i + 1, 11] = DtDatas.Rows[i]["OTEstimationHrs"].ToString();
                //        GrdLateDeduction[i + 1, 12] = DtDatas.Rows[i]["PermissionHours"].ToString();
                //        GrdLateDeduction[i + 1, 13] = DtDatas.Rows[i]["AttendanceStatus"].ToString();
                //        GrdLateDeduction[i + 1, 14] = DtDatas.Rows[i]["WorkedHalfTime"].ToString();

                //        for (int i = 1; i < GrdLateDeduction.Rows.Count; i++)
                //        {

                //            int a = Convert.ToInt16(GrdLateDeduction[i + 1, 8]);
                //            string b = Convert.ToString(GrdLateDeduction[i + 1, 12]);
                //            if (a >= 3 && b == "")
                //            {

                //                C1.Win.C1FlexGrid.CellStyle cc = this.GrdLateDeduction.Styles.Add("ColumnColor");
                //                cc.BackColor = Color.Red;
                //                this.GrdLateDeduction.Rows[i].Style = this.GrdLateDeduction.Styles["ColumnColor"];
                //            }
                //        }

                //    }
                //    SW.SWRowHeaderNocomp(GrdLateDeduction);



                //}
                

                //SWRowHeaderNocompNew(GrdLateDeduction);
            }
           
        }
        public void SWRowHeaderNocompNew(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 1; y < gv.Rows.Count - 1; y++)
                {
                    gv[y + 1, 0] = "" + Convert.ToString(y + 0) + "";
                }
            }
        }
        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            GrdLateDeduction.DataSource = null;
            GrdLateDeduction.Rows.Count = 1;
            TxtEmpCode.Clear();
            TxtEmpName.Clear();
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdLateDeduction.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {

            PrintDocument pd = GrdLateDeduction.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdLateDeduction.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP5.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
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
            switch (_strOpt)
            {
                case "Employee":

                    SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster where WorkingStatus='Active'", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Employee":
                        TxtEmpCode.Text = FrmView.listvar;
                        TxtEmpName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtEmpCode_DockChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LateDeductionReport");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LateDeductionReport");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LateDeductionReport");
                FrmV.Show(this);
                e.Handled = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_Leave(object sender, EventArgs e)
        {

            try
            {
                LblF11.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_Enter(object sender, EventArgs e)
        {

            try
            {
                LblF11.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LateDeductionReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            this.Hide();
        }
    }
}
