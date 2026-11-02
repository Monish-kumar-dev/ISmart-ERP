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
    public partial class FrmInOutDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmInOutDetails()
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

        private void FrmInOutDetails_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdInOut);
                SW.SWRowHeaderNo(GrdInOut);
                TxtEmployeeCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmInOutDetails_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmInOutDetails_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    //Environment.Exit(0);
                }
                this.Hide();
                e.Cancel = true;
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
                case "EmployeeMaster":
                  //  SW.SWComSearch("select distinct EmployeeCode,EmployeeName,SwapCardNo from Tbl_EmployeeMaster Where WorkingStatus='Active'", "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "SwapCardNo", "SwapCard No", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct SwapCardNo,EmployeeName,EmployeeCode from Tbl_EmployeeMaster Where WorkingStatus='Active'", "EmployeeMaster", "SwapCardNo", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "EmployeeCode", "EmpId", "", "", "", "", "", "", "", "", "", 0, "");
                  
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EmployeeMaster":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    TxtEmployeeCode1.Text = FrmView.ListSubVar1;
                    //TxtEmployeeCode1.Text = SW.SWGet_NameTwo("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmployeeCode.Text, "EmployeeName", TxtEmployeeName.Text);
               
                    TxtDate.Focus();
                    break;
            }
        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmployeeMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InOutDetails");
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS1, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1)
                {
                    Callsearch("EmployeeMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InOutDetails");
                    FrmV.ShowDialog(this);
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EmployeeMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InOutDetails");
                    FrmV.ShowDialog(this);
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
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

        private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                TimeLoad();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Enter(object sender, EventArgs e)
        {

        }

      

        private void TxtDate_TextChanged(object sender, EventArgs e)
        {

        }


        private void GrdInOut_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdInOut.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdInOut.CurrentCell.ColumnIndex == 2)
                    {
                        if (MessageBox.Show("Do you want to Delete the Time?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            DataTable DtData = new DataTable();
                            DtData = BL.InOutDetails(TxtEmployeeCode.Text, TxtDate.Text, Convert.ToString(GrdInOut.CurrentRow.Cells[0].Value),
                                Convert.ToString(GrdInOut.CurrentRow.Cells[1].Value), "Delete", MdlAuto.StrUserName, SW.SWDateNow(), MdlAuto.StrComputerName,TxtPunchDate.Text);

                            TimeLoad();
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

        private void GrdInOut_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInOut);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInOut_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInOut);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWTime(keyascii, TxtTime);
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to Add the Time?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        string Swap = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode1.Text);
                        if (!string.IsNullOrEmpty(Swap))
                        {
                            if (TxtPunchDate.Text != TxtDate.Text)
                            {
                                DateTime PunchValidate = Convert.ToDateTime(TxtDate.Text).AddDays(1);
                                DateTime PunchValidate1 = Convert.ToDateTime(TxtPunchDate.Text);
                                if (PunchValidate != PunchValidate1)
                                {
                                    MessageBox.Show("Punch date allowed extra one day");
                                    TxtPunchDate.Text = TxtDate.Text;
                                    return;
                                }
                            }

                            DataTable DtData = new DataTable();
                            DtData = BL.InOutDetails(TxtEmployeeCode.Text, TxtDate.Text, TxtTime.Text,
                                CmbInOut.Text, "Insert", MdlAuto.StrUserName, SW.SWDateNow(), MdlAuto.StrComputerName, TxtPunchDate.Text);

                            String StrErrorResult;
                            DataTable dt = new DataTable();
                            StrErrorResult = BL.checkErrorinDatatable(dt);
                            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                            {
                                MdlAuto.Attendancerefresh = 1;
                                TimeLoad();
                                TxtTime.Clear();
                                CmbInOut.SelectedIndex = -1;
                            }
                            else
                            {
                                MdlAuto.Attendancerefresh = 0;
                                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                            }
                        }
                        else
                        {
                            MessageBox.Show("Swap card No should not be empty.please map corressponding swap card no in employee master");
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
                GrdInOut.Rows.Clear();
                SW.SWCntrlsClear(this);
                TxtPunchDate.Text = "";
                TxtDate.Text = "";
                TxtEmployeeCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TimeLoad()
        {
            if (TxtEmployeeCode.Text != "" && TxtDate.Text.Length == 10)
            {
                if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                {
                    MessageBox.Show("Date should not be greater then current date", CompanyName);
                    TxtDate.Text = "";
                    GrdInOut.Rows.Clear();
                    TxtDate.Focus();
                    return;
                }
                else
                {
                    GrdInOut.Rows.Clear();
                    DataTable DtData = new DataTable();
                    //DtData = BL.InOutDetails(TxtEmployeeCode.Text, Convert.ToDateTime(TxtDate.Text), TxtTime.Text, CmbInOut.Text,
                    //    "Select", MdlAuto.StrUserName, SW.SWDateNow(), MdlAuto.StrComputerName);
                    //DataTable DT3 = BL.SelectAttendance2(Convert.ToDateTime(TxtDate.Text).ToString("dd MMM yyyy"), TxtEmployeeCode.Text, "", "", "", "Intime");
                    //DataTable DT2 = BL.SelectAttendance2(Convert.ToDateTime(TxtDate.Text).ToString("dd MMM yyyy"), TxtEmployeeCode.Text, "", "", "", "OutTime");

                    DataTable DT3 = BL.InOutDetails(TxtEmployeeCode.Text, TxtDate.Text, TxtTime.Text,
                            CmbInOut.Text, "Intime", MdlAuto.StrUserName, SW.SWDateNow(), MdlAuto.StrComputerName, TxtPunchDate.Text);
                    DataTable DT2 = BL.InOutDetails(TxtEmployeeCode.Text, TxtDate.Text, TxtTime.Text,
                         CmbInOut.Text, "Outtime", MdlAuto.StrUserName, SW.SWDateNow(), MdlAuto.StrComputerName, TxtPunchDate.Text);

                    GrdInOut.Rows.Clear();
                    if ((DT3.Rows.Count > 0))
                    {
                        for (int i = 0; i <= DT3.Rows.Count - 1; i++)
                        {
                            GrdInOut.Rows.Add();
                            GrdInOut.Rows[i].Cells[0].Value = DT3.Rows[i]["CHECKTIME"].ToString();
                            GrdInOut.Rows[i].Cells[1].Value = "In";
                        }
                    }
                     if ((DT2.Rows.Count > 0))
                     {
                         for (int i = 0; i <= DT2.Rows.Count - 1; i++)
                         {
                             GrdInOut.Rows.Add();
                             GrdInOut.Rows[GrdInOut.Rows.Count - 2].Cells[0].Value = DT2.Rows[i]["CHECKTIME"].ToString();
                             GrdInOut.Rows[GrdInOut.Rows.Count - 2].Cells[1].Value = "Out";
                         }
                     }

                     if (GrdInOut.Rows.Count > 1)
                     {
                         DateTime dtFrom = Convert.ToDateTime(GrdInOut.Rows[0].Cells[0].Value);
                         DateTime dtTo = Convert.ToDateTime(GrdInOut.Rows[1].Cells[0].Value);

                         TimeSpan duration = (dtTo).Subtract(dtFrom);
                         TxtWorkedHrs.Text = duration.ToString();
                     }


                    //DataSet ds = new DataSet();
                    //ds = BL.ShowINOUTDetails(TxtEmployeeCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"));

                    //GrdInOut.Rows.Clear();
                    //DataTable DtDetail1 = new DataTable();
                    //DtDetail1 = ds.Tables[0];

                    //for (int i = 0; i <= DtData.Rows.Count - 1; i++)
                    //{
                    //    GrdInOut.Rows.Add();
                    //    if (Convert.ToString(DtData.Rows[i]["AttendanceTime"].ToString()) == "")
                    //    {
                    //        GrdInOut.Rows[i].Cells[0].Value = "";
                    //    }
                    //    else
                    //    {
                    //        GrdInOut.Rows[i].Cells[0].Value = DtData.Rows[i]["AttendanceTime"].ToString().Substring(0, 8);
                    //    }
                    //    GrdInOut.Rows[i].Cells[1].Value = DtData.Rows[i]["INOutFlag"].ToString();
                    //}

                    //if (Convert.ToString(DtDetail1.Rows[0]["InOutworkedTIme"].ToString()) == "")
                    //{
                    //    TxtWorkedHrs.Text = "";
                    //}
                    //else
                    //{
                    //    TxtWorkedHrs.Text = DtDetail1.Rows[0]["InOutworkedTIme"].ToString().Substring(0, 5);
                    //}
                }
            }
        }

        public void call(string Employeecode, string EmployeeName,string date)
        {
            //TxtEmployeeCode.Text = Employeecode;
            //TxtEmployeeName.Text = EmployeeName;
            //TxtDate.Text = date;
            //dpkAttendanceDate.Value = Convert.ToDateTime(date);
            //dateTimePicker1.Value = Convert.ToDateTime(date);
            //TxtPunchDate.Text = date;
            //TimeLoad();

            String EmpCode = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", Employeecode);
            // TxtEmployeeCode.Text = Employeecode;
            TxtEmployeeCode.Text = EmpCode;
            TxtEmployeeName.Text = EmployeeName;
            TxtEmployeeCode1.Text = Employeecode;
            TxtDate.Text = date;
            dpkAttendanceDate.Value = Convert.ToDateTime(date);
            dateTimePicker1.Value = Convert.ToDateTime(date);
            TxtPunchDate.Text = date;
            TimeLoad();
        }


        private void dpkAttendanceDate_ValueChanged(object sender, EventArgs e)
        {
            if (dpkAttendanceDate.Text != "")
            {
                TxtDate.Text = Convert.ToDateTime(dpkAttendanceDate.Text).ToString("dd/MM/yyyy");
                TxtPunchDate.Text = Convert.ToDateTime(dpkAttendanceDate.Text).ToString("dd/MM/yyyy");
                dateTimePicker1.Value = dpkAttendanceDate.Value;
                TimeLoad();
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            if (dateTimePicker1.Text == "")
            {
                return;
            }
            if (TxtDate.Text != "")
            {
                TxtPunchDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                if (Convert.ToString(TxtPunchDate.Text) != "")
                {
                    if (TxtPunchDate.Text != TxtDate.Text)
                    {
                        DateTime PunchValidate = Convert.ToDateTime(TxtDate.Text).AddDays(1);
                        DateTime PunchValidate1 = Convert.ToDateTime(TxtPunchDate.Text);
                        if (PunchValidate != PunchValidate1)
                        {
                            MessageBox.Show("Punch date allowed extra one day");
                            TxtPunchDate.Text = TxtDate.Text;
                        }
                    }
                }
            }
            else
            {
                MessageBox.Show("Date Should not be empty");
            }
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtDate);
                        e.Handled = true;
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            TxtPunchDate.Text = TxtDate.Text;
        }

    }
}
