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
    public partial class FrmApprovalMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntEmpCell = 0;

        DataTable dt = new DataTable();

      
       
        

        public FrmApprovalMaster()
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

        private void FrmApprovalMaster_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("HR", "Approval Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
                SW.SWFormColor(this);
                SW.SWGridColor(GrdApproval);
                SW.SWRowHeaderNo(GrdApproval);
                GrdApproval.Focus();
                DataTable Dt1 = new DataTable();
                Dt1 = BL.ApprovalMaster(Dt1, "Select");
                if (Dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt1.Rows.Count; i++)
                    {
                        GrdApproval.Rows.Add();
                        GrdApproval.Rows[i].Cells[0].Value = Dt1.Rows[i]["DepartmentCode"].ToString();
                        DataTable Dt2 = new DataTable();
                        Dt2 = BL.DeleteDepartmentMaster(Dt1.Rows[i]["DepartmentCode"].ToString(), "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[1].Value = Dt2.Rows[0]["DepartmentName"].ToString();
                        }
                        GrdApproval.Rows[i].Cells[2].Value = Dt1.Rows[i]["Activity"].ToString();
                        GrdApproval.Rows[i].Cells[3].Value = Dt1.Rows[i]["FirstLevelApproval"].ToString();
                        GrdApproval.Rows[i].Cells[5].Value = Dt1.Rows[i]["ScondLevelApproval"].ToString();
                        GrdApproval.Rows[i].Cells[7].Value = Dt1.Rows[i]["ThirdLevelApproval"].ToString();

                        Dt2 = BL.SelectEmployeeMaster(Dt1.Rows[i]["FirstLevelApproval"].ToString(), "", "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[4].Value = Dt2.Rows[0]["EmployeeName"].ToString();
                        }
                        Dt2 = BL.SelectEmployeeMaster(Dt1.Rows[i]["ScondLevelApproval"].ToString(), "", "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[6].Value = Dt2.Rows[0]["EmployeeName"].ToString();
                        }
                        Dt2 = BL.SelectEmployeeMaster(Dt1.Rows[i]["ThirdLevelApproval"].ToString(), "", "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[8].Value = Dt2.Rows[0]["EmployeeName"].ToString();
                        }

                    }
                }


                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select Distinct DepartmentCode,Activity,FirstLevelApproval,ScondLevelApproval,ThirdLevelApproval From Tbl_ApprovalMaster", con);
                //TheReader = cmd.ExecuteReader();
                //int row = 0;
                //if (TheReader.HasRows)
                //{
                //    while (TheReader.Read())
                //    {
                //        GrdApproval.Rows.Add();
                //        GrdApproval.Rows[row].Cells[0].Value = TheReader["DepartmentCode"].ToString();
                //        GrdApproval.Rows[row].Cells[1].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                //        GrdApproval.Rows[row].Cells[2].Value = TheReader["Activity"].ToString();
                //        GrdApproval.Rows[row].Cells[3].Value = TheReader["FirstLevelApproval"].ToString();
                //        GrdApproval.Rows[row].Cells[4].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["FirstLevelApproval"].ToString());
                //        GrdApproval.Rows[row].Cells[5].Value = TheReader["ScondLevelApproval"].ToString();
                //        GrdApproval.Rows[row].Cells[6].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["ScondLevelApproval"].ToString());
                //        GrdApproval.Rows[row].Cells[7].Value = TheReader["ThirdLevelApproval"].ToString();
                //        GrdApproval.Rows[row].Cells[8].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["ThirdLevelApproval"].ToString());
                //        row += 1;
                //    }
                //}
                if (GrdApproval.RowCount > 1)
                {
                    SW.SWFormButtonStatus(this, "Update");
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

        private void FrmApprovalMaster_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmApprovalMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("HR", "Approval Master");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "DepartmentMaster":
                    SW.SWComSearch("select distinct DepartmentCode,DepartmentName from Tbl_DepartmentMaster", "DepartmentMaster", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "EmployeeMaster":
                    if (GrdApproval.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (GrdApproval.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster Where EmployeeCode!='" + Convert.ToString(GrdApproval.CurrentRow.Cells[3].Value) + "'", "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (GrdApproval.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster Where EmployeeCode!='" + Convert.ToString(GrdApproval.CurrentRow.Cells[3].Value) + "' and EmployeeCode!='" + Convert.ToString(GrdApproval.CurrentRow.Cells[5].Value) + "'", "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "DepartmentMaster":
                    int RowCount = GrdApproval.RowCount;
                    if ((GrdApproval.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = GrdApproval.RowCount;
                        GrdApproval.Rows.Add();
                        GrdApproval.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                        GrdApproval.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                        GrdApproval.Rows[RowCount - 1].Cells[2].Selected = true;
                        GrdApproval.CurrentCell = GrdApproval.Rows[RowCount - 1].Cells[2];
                    }
                    else
                    {
                        RowCount = GrdApproval.RowCount;
                        GrdApproval.CurrentRow.Cells[0].Value = FrmView.listvar;
                        GrdApproval.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                        GrdApproval.CurrentRow.Cells[2].Selected = true;
                        GrdApproval.CurrentCell = GrdApproval.CurrentRow.Cells[2];
                    }
                    break;
                case "EmployeeMaster":
                    RowCount = GrdApproval.RowCount;
                    GrdApproval.CurrentRow.Cells[IntEmpCell - 1].Value = FrmView.listvar;
                    GrdApproval.CurrentRow.Cells[IntEmpCell].Value = FrmView.ListSubVar;
                    if (IntEmpCell == 8)
                    {

                    }
                    else
                    {
                        GrdApproval.CurrentRow.Cells[IntEmpCell + 2].Selected = true;
                        GrdApproval.CurrentCell = GrdApproval.CurrentRow.Cells[IntEmpCell + 2];
                    }
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DepartmentCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Activity", typeof(String)));
            DtData.Columns.Add(new DataColumn("FirstLevelApproval", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScondLevelApproval", typeof(String)));
            DtData.Columns.Add(new DataColumn("ThirdLevelApproval", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdApproval.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["DepartmentCode"] = Convert.ToString(GrdApproval.Rows[i].Cells[0].Value);
                DRow["Activity"] = Convert.ToString(GrdApproval.Rows[i].Cells[2].Value);
                DRow["FirstLevelApproval"] = Convert.ToString(GrdApproval.Rows[i].Cells[3].Value);
                DRow["ScondLevelApproval"] = Convert.ToString(GrdApproval.Rows[i].Cells[5].Value);
                DRow["ThirdLevelApproval"] = Convert.ToString(GrdApproval.Rows[i].Cells[7].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.ApprovalMaster(DtAllocate, Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("HR", "Approval Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWCntrlsClear(this);
                GrdApproval.Rows.Clear();
                this.Close();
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
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdApproval))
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
                    SW.SetFunctionalrights("HR", "Approval Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdApproval.Rows.Clear();
                    StrAction = "Save";
                    this.Close();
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

        private void GrdApproval_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdApproval.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("DepartmentMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                    FrmV.ShowDialog(this);
                }
                if (Convert.ToString(GrdApproval.CurrentRow.Cells[1].Value) != "" || GrdApproval.CurrentRow.Cells[0].Value != null)
                {
                    if (GrdApproval.CurrentCell.ColumnIndex == 4)
                    {
                        IntEmpCell = 4;
                        Callsearch("EmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                        FrmV.ShowDialog(this);
                    }
                    else if (GrdApproval.CurrentCell.ColumnIndex == 6)
                    {
                        if (Convert.ToString(GrdApproval.CurrentRow.Cells[4].Value) != "")
                        {
                            IntEmpCell = 6;
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else if (GrdApproval.CurrentCell.ColumnIndex == 8)
                    {
                        if (Convert.ToString(GrdApproval.CurrentRow.Cells[6].Value) != "")
                        {
                            IntEmpCell = 8;
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                            FrmV.ShowDialog(this);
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

        private void GrdApproval_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdApproval.CurrentCell.ColumnIndex == 1)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdApproval.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblInsertRow.Visible = true;
                if (Convert.ToString(GrdApproval.CurrentRow.Cells[1].Value) != "" || GrdApproval.CurrentRow.Cells[0].Value != null)
                {
                    if (GrdApproval.CurrentCell.ColumnIndex == 4 || GrdApproval.CurrentCell.ColumnIndex == 6 || GrdApproval.CurrentCell.ColumnIndex == 8)
                    {
                        LblHelp1.Visible = true;
                    }
                }
                for (int i = 0; i < GrdApproval.RowCount - 1; i++)
                {
                    if (GrdApproval.RowCount > 1)
                    {
                        if (Convert.ToString(GrdApproval.Rows[i].Cells[0].Value) != "" && GrdApproval.Rows[i].Cells[0].Value != null)
                        {
                            if (SW.SWGridCheckReaptedRowTwo(GrdApproval, Convert.ToString(GrdApproval.Rows[i].Cells[0].Value), Convert.ToString(GrdApproval.Rows[i].Cells[2].Value), Convert.ToString(GrdApproval.Rows[i + 1].Cells[0].Value), Convert.ToString(GrdApproval.Rows[i + 1].Cells[2].Value)) == false)
                            {
                                MessageBox.Show("Same Data Repeated", SW.strCompanyName);
                                for (int j = 0; j < GrdApproval.ColumnCount; j++)
                                {
                                    GrdApproval.Rows[i + 1].Cells[j].Value = "";
                                }
                            }
                        }
                    }
                }
                if (Convert.ToString(GrdApproval.CurrentRow.Cells[0].Value) == "" || GrdApproval.CurrentRow.Cells[0].Value == null)
                {
                    GrdApproval.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdApproval.CurrentRow.Cells[2].ReadOnly = false;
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

        private void GrdApproval_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblInsertRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdApproval_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdApproval, 1, 13);
                }
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    if (GrdApproval.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("DepartmentMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                        FrmV.ShowDialog(this);
                    }
                    if (Convert.ToString(GrdApproval.CurrentRow.Cells[1].Value) != "" || GrdApproval.CurrentRow.Cells[0].Value != null)
                    {
                        if (GrdApproval.CurrentCell.ColumnIndex == 4)
                        {
                            IntEmpCell = 4;
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                            FrmV.ShowDialog(this);
                        }
                        else if (GrdApproval.CurrentCell.ColumnIndex == 6)
                        {
                            if (Convert.ToString(GrdApproval.CurrentRow.Cells[4].Value) != "")
                            {
                                IntEmpCell = 6;
                                Callsearch("EmployeeMaster");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                                FrmV.ShowDialog(this);
                            }
                        }
                        else if (GrdApproval.CurrentCell.ColumnIndex == 8)
                        {
                            if (Convert.ToString(GrdApproval.CurrentRow.Cells[6].Value) != "")
                            {
                                IntEmpCell = 8;
                                Callsearch("EmployeeMaster");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                                FrmV.ShowDialog(this);
                            }
                        }
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdApproval);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdApproval.Rows.Insert(GrdApproval.CurrentRow.Index, DataGrid);
                }
                else if (e.KeyCode == Keys.Delete)
                {
                    if (Convert.ToString(GrdApproval.CurrentRow.Cells[1].Value) != "" || GrdApproval.CurrentRow.Cells[0].Value != null)
                    {
                        if (GrdApproval.CurrentCell.ColumnIndex == 4)
                        {
                            GrdApproval.CurrentRow.Cells[3].Value = "";
                            GrdApproval.CurrentRow.Cells[4].Value = "";
                        }
                        else if (GrdApproval.CurrentCell.ColumnIndex == 6)
                        {
                            GrdApproval.CurrentRow.Cells[5].Value = "";
                            GrdApproval.CurrentRow.Cells[6].Value = "";
                        }
                        else if (GrdApproval.CurrentCell.ColumnIndex == 8)
                        {
                            GrdApproval.CurrentRow.Cells[7].Value = "";
                            GrdApproval.CurrentRow.Cells[8].Value = "";
                        }
                    }
                }
                SW.SWRowHeaderNo(GrdApproval);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdApproval.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("DepartmentMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                        FrmV.ShowDialog(this);
                    }
                    if (Convert.ToString(GrdApproval.CurrentRow.Cells[1].Value) != "" || GrdApproval.CurrentRow.Cells[0].Value != null)
                    {
                        if (GrdApproval.CurrentCell.ColumnIndex == 4)
                        {
                                    IntEmpCell = 4;
                                    Callsearch("EmployeeMaster");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                                    FrmV.ShowDialog(this);
                        }
                        else if (GrdApproval.CurrentCell.ColumnIndex == 6)
                        {
                            if (Convert.ToString(GrdApproval.CurrentRow.Cells[4].Value) != "")
                            {
                                IntEmpCell = 6;
                                Callsearch("EmployeeMaster");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                                FrmV.ShowDialog(this);
                            }
                        }
                        else if (GrdApproval.CurrentCell.ColumnIndex == 8)
                        {
                            if (Convert.ToString(GrdApproval.CurrentRow.Cells[6].Value) != "")
                            {
                                IntEmpCell = 8;
                                Callsearch("EmployeeMaster");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovalMaster");
                                FrmV.ShowDialog(this);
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

        private void GrdApproval_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdApproval);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmApprovalMaster_Activated(object sender, EventArgs e)
        {
            try
            {
                DataTable Dt1 = new DataTable();
                Dt1 = BL.ApprovalMaster(Dt1, "Select");
                if (Dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt1.Rows.Count; i++)
                    {
                        GrdApproval.Rows.Add();
                        GrdApproval.Rows[i].Cells[0].Value = Dt1.Rows[i]["DepartmentCode"].ToString();
                        DataTable Dt2 = new DataTable();
                        Dt2 = BL.DeleteDepartmentMaster(Dt1.Rows[i]["DepartmentCode"].ToString(), "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[1].Value = Dt2.Rows[0]["DepartmentName"].ToString();
                        }
                        GrdApproval.Rows[i].Cells[2].Value = Dt1.Rows[i]["Activity"].ToString();
                        GrdApproval.Rows[i].Cells[3].Value = Dt1.Rows[i]["FirstLevelApproval"].ToString();
                        GrdApproval.Rows[i].Cells[5].Value = Dt1.Rows[i]["ScondLevelApproval"].ToString();
                        GrdApproval.Rows[i].Cells[7].Value = Dt1.Rows[i]["ThirdLevelApproval"].ToString();

                        Dt2 = BL.SelectEmployeeMaster(Dt1.Rows[i]["FirstLevelApproval"].ToString(), "", "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[4].Value = Dt2.Rows[0]["EmployeeName"].ToString();
                        }
                        Dt2 = BL.SelectEmployeeMaster(Dt1.Rows[i]["ScondLevelApproval"].ToString(), "", "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[6].Value = Dt2.Rows[0]["EmployeeName"].ToString();
                        }
                        Dt2 = BL.SelectEmployeeMaster(Dt1.Rows[i]["ThirdLevelApproval"].ToString(), "", "Select");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdApproval.Rows[i].Cells[8].Value = Dt2.Rows[0]["EmployeeName"].ToString();
                        }

                    }
                }
                if (GrdApproval.RowCount > 0)
                {
                    SW.SWFormButtonStatus(this, "Update");
                }

                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
