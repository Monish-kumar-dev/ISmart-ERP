using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmAttendanceTemp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BlayerObj = new Blayer();
        DataTable DtDetail = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer();

        String StrAction;

        public FrmAttendanceTemp()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmAttendanceTemp_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWGridColor(gvAttendance);
            SW.SWRowHeaderNo(gvAttendance);
            SW.SWGridColor(gvDetials);
            SW.SWRowHeaderNo(gvDetials);
            SW.SWGridColor(GrdSAttendance);
            SW.SWRowHeaderNo(GrdSAttendance);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FillGrid();
            dpkAttendanceDate.Focus();
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(dpkAttendanceDate.Text).ToString("dd/MM/yyyy");               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 7)
                {
                    string EmployeeCode = (string)gvAttendance.Rows[e.RowIndex].Cells[0].Value;
                    GrpDetails.Visible = true;
                    GrpDetails.BringToFront();

                    DataView dv = DtDetail.AsDataView();
                    dv.RowFilter = "EmployeeCode='" + EmployeeCode + "'";

                    // gvDetials.DataSource = dv;
                    gvDetials.Rows.Clear();

                    DataTable dt = new DataTable();
                    dt = dv.ToTable();

                    int j = 0;

                    for (int i = 0; i <= dv.Count - 1; i++)
                    {
                        if (dt.Rows[i]["InTime"].ToString() != "")
                        {
                            gvDetials.Rows.Add();

                            gvDetials.Rows[j].Cells[0].Value = dt.Rows[i]["intime"].ToString();
                            gvDetials.Rows[j].Cells[1].Value = dt.Rows[i]["outtime"].ToString();
                            gvDetials.Rows[j].Cells[2].Value = dt.Rows[i]["duration"].ToString();
                            j = j + 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            GrpDetails.Visible = false;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult result;
                result = MessageBox.Show("Do you want to Save the details?", "Attendance", MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    DataSet ds = new DataSet();
                    ds.Tables.Add();
                    ds.Tables[0].Columns.Add("EmployeeCode");
                    ds.Tables[0].Columns.Add("EmployeeName");
                    ds.Tables[0].Columns.Add("InTime");
                    ds.Tables[0].Columns.Add("OutTime");
                    ds.Tables[0].Columns.Add("WorkingHrs");
                    ds.Tables[0].Columns.Add("LateCount");
                    ds.Tables[0].Columns.Add("LateMinute");
                    ds.Tables[0].Columns.Add("UserId");
                    ds.Tables[0].Columns.Add("AttendanceStatus");
                    ds.Tables[0].Columns.Add("WorkedHalfTime");
                    ds.Tables[0].Columns.Add("LessThen8HrsWorked");

                    for (int i = 0; i <= gvAttendance.Rows.Count - 1; i++)
                    {
                        DataRow dr = ds.Tables[0].NewRow();

                        ds.Tables[0].Rows.Add(dr);
                        ds.Tables[0].Rows[i]["EmployeeCode"] = gvAttendance.Rows[i].Cells[0].Value;
                        ds.Tables[0].Rows[i]["EmployeeName"] = gvAttendance.Rows[i].Cells[1].Value;
                        ds.Tables[0].Rows[i]["InTime"] = gvAttendance.Rows[i].Cells[2].Value;
                        ds.Tables[0].Rows[i]["OutTime"] = gvAttendance.Rows[i].Cells[3].Value;
                        ds.Tables[0].Rows[i]["WorkingHrs"] = gvAttendance.Rows[i].Cells[4].Value;
                        if (Convert.ToString(gvAttendance.Rows[i].Cells[5].Value) == "")
                        {
                            ds.Tables[0].Rows[i]["LateCount"] = "0";
                        }
                        else
                        {
                            ds.Tables[0].Rows[i]["LateCount"] = gvAttendance.Rows[i].Cells[5].Value;
                        }
                        ds.Tables[0].Rows[i]["LateMinute"] = gvAttendance.Rows[i].Cells[6].Value;
                        ds.Tables[0].Rows[i]["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                        ds.Tables[0].Rows[i]["AttendanceStatus"] = gvAttendance.Rows[i].Cells[9].Value;
                        ds.Tables[0].Rows[i]["WorkedHalfTime"] = gvAttendance.Rows[i].Cells[10].Value;
                        ds.Tables[0].Rows[i]["LessThen8HrsWorked"] = gvAttendance.Rows[i].Cells[11].Value;
                    }

                    DataTable dt = new DataTable();

                    dt = BlayerObj.AttendanceSave("Insert", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), ds, "", "", dt, dt);

                    if (dt.Rows[0][0].ToString() == "Saved Successfully")
                    {

                        if (BtnSubmit.Text == "&Submit")
                        {
                            //MessageBox.Show("Details are saved");
                        }
                        else
                        {
                            //MessageBox.Show("Details are updated");
                        }
                        gvDetials.Rows.Clear();
                        TxtDate.Clear();
                        StrAction = "Save";
                        gvAttendance.Rows.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Clear();
                gvAttendance.Rows.Clear();
                gvDetials.Rows.Clear();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvDetials_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvDetials);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvDetials_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvDetials);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlDesination_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAttendance.SelectedTab.Text == "Edit")
                {
                    //FillGrid();
                    //gvAttendance.Rows.Clear();
                    //gvDetials.Rows.Clear();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                //TheReader.Close();
                //con.Close();
            }
        }

        private void SearchDPT_Validated(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void GrdSAttendance_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSAttendance.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSAttendance.CurrentCell.ColumnIndex == 1)
                    {
                        StrAction = "Update";
                        TxtDate.Text = Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[0].Value).ToString("dd/MM/yyyy");
                        DisplayDtTable(Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[0].Value).ToString("dd/MMM/yyyy"), "Select");
                        TbCtrlAttendance.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSAttendance.CurrentCell.ColumnIndex == 2)
                    {
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BlayerObj.SelectAttendance(Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[0].Value).ToString("dd/MMM/yyyy"), "Delete","","");
                            StrDeleteErrorResult = BlayerObj.checkErrorinDatatableDelete(DeleteDtData);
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
                            FillGrid();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSAttendance_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSAttendance_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSAttendance.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select Distinct AttendanceDate From Tbl_Attendance order by AttendanceDate Desc", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    GrdSAttendance.Rows.Add();
                    GrdSAttendance.Rows[row].Cells[0].Value = Convert.ToDateTime(TheReader["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                    row += 1;
                }
            }
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDate.Text.Length == 10)
                {
                    if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                    {
                        MessageBox.Show("Date should not be greater then current date", CompanyName);
                        TxtDate.Clear();
                        gvAttendance.Rows.Clear();
                        return;
                    }
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy")) == false)
                        {
                            TxtDate.Text = "";
                            TxtDate.Focus();
                        }
                        else
                        {
                            DataSet ds = new DataSet();
                            ds = BlayerObj.ShowAttendanceDetailsTemp(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"));

                            gvAttendance.Rows.Clear();
                            DtDetail = ds.Tables[1];

                            for (int i = 0; i <= ds.Tables[0].Rows.Count - 1; i++)
                            {
                                // gvAttendance.DataSource = ds.Tables[0];
                                gvAttendance.Rows.Add();
                                gvAttendance.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["EmployeeCode"];
                                gvAttendance.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["EmployeeName"];
                                if (Convert.ToString(ds.Tables[0].Rows[i]["InTime"].ToString()) == "")
                                {
                                    gvAttendance.Rows[i].Cells[2].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["InTime"].ToString().Substring(0, 5);
                                }
                                if (Convert.ToString(ds.Tables[0].Rows[i]["OutTime"].ToString()) == "")
                                {
                                    gvAttendance.Rows[i].Cells[3].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["OutTime"].ToString().Substring(0, 5);
                                }
                                if (Convert.ToString(ds.Tables[0].Rows[i]["InOutworkedTIme"]) == "00:00:00.0000000")
                                {
                                    gvAttendance.Rows[i].Cells[4].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["InOutworkedTIme"].ToString().Substring(0, 5);
                                } 
                                if (Convert.ToString(ds.Tables[0].Rows[i]["LateCount"]) == "0")
                                {
                                    gvAttendance.Rows[i].Cells[5].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["LateCount"];
                                }
                                gvAttendance.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["LateMin"];
                                if (Convert.ToString(ds.Tables[0].Rows[i]["LessThen8Hrs"]) == "00:00:00")
                                {
                                    gvAttendance.Rows[i].Cells[11].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[11].Value = ds.Tables[0].Rows[i]["LessThen8Hrs"].ToString().Substring(0, 5);
                                }

                                if ((ds.Tables[0].Rows[i]["InTime"].ToString() == "") && (ds.Tables[0].Rows[i]["OutTime"].ToString() == "") && (ds.Tables[0].Rows[i]["InOutworkedTIme"].ToString() == ""))
                                {
                                    gvAttendance.Rows[i].Cells[8].Value = "User";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[8].Value = "System";
                                }
                                gvAttendance.Rows[i].Cells[9].Value = ds.Tables[0].Rows[i]["AttendanceStatus"];
                                gvAttendance.Rows[i].Cells[10].Value = ds.Tables[0].Rows[i]["WorkedHalfTime"];
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtDate, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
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
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDate.Text != "")
                {
                    if (TxtDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDate.Text);
                        TxtDate.Clear();
                        TxtDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtDate.Text.Length == 10)
                {
                    if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                    {
                        MessageBox.Show("Date should not be greater then current date", CompanyName);
                        TxtDate.Clear();
                        gvAttendance.Rows.Clear();
                        return;
                    }
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy")) == false)
                        {
                            TxtDate.Text = "";
                            TxtDate.Focus();
                        }
                        else
                        {
                            DataSet ds = new DataSet();
                            ds = BlayerObj.ShowAttendanceDetailsTemp(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"));

                            gvAttendance.Rows.Clear();
                            DtDetail = ds.Tables[1];
                            
                            for (int i = 0; i <= ds.Tables[0].Rows.Count - 1; i++)
                            {
                                // gvAttendance.DataSource = ds.Tables[0];
                                gvAttendance.Rows.Add();
                                gvAttendance.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["EmployeeCode"];
                                gvAttendance.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["EmployeeName"];
                                if (Convert.ToString(ds.Tables[0].Rows[i]["InTime"].ToString()) == "")
                                {
                                    gvAttendance.Rows[i].Cells[2].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["InTime"].ToString().Substring(0, 5);
                                }
                                if (Convert.ToString(ds.Tables[0].Rows[i]["OutTime"].ToString()) == "")
                                {
                                    gvAttendance.Rows[i].Cells[3].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["OutTime"].ToString().Substring(0, 5);
                                }
                                if (Convert.ToString(ds.Tables[0].Rows[i]["InOutworkedTIme"]) == "00:00:00.0000000")
                                {
                                    gvAttendance.Rows[i].Cells[4].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["InOutworkedTIme"].ToString().Substring(0, 5);
                                } 
                                if (Convert.ToString(ds.Tables[0].Rows[i]["LateCount"]) == "0")
                                {
                                    gvAttendance.Rows[i].Cells[5].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["LateCount"];
                                }
                                gvAttendance.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["LateMin"];
                                if (Convert.ToString(ds.Tables[0].Rows[i]["LessThen8Hrs"]) == "00:00:00")
                                {
                                    gvAttendance.Rows[i].Cells[11].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[11].Value = ds.Tables[0].Rows[i]["LessThen8Hrs"].ToString().Substring(0, 5);
                                }

                                if ((ds.Tables[0].Rows[i]["InTime"].ToString() == "") && (ds.Tables[0].Rows[i]["OutTime"].ToString() == "") && (ds.Tables[0].Rows[i]["InOutworkedTIme"].ToString() == ""))
                                {
                                    gvAttendance.Rows[i].Cells[8].Value = "User";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[8].Value = "System";

                                }
                                //string A = Convert.ToString(gvAttendance.Rows[i].Cells[2].Value);
                                //if (Convert.ToString(gvAttendance.Rows[i].Cells[2].Value) == "")
                                //{
                                //    gvAttendance.Rows[i].Cells[9].Value = "Absent";
                                //}
                                //else
                                //{
                                //    gvAttendance.Rows[i].Cells[9].Value = "Present";
                                //}
                                gvAttendance.Rows[i].Cells[9].Value = ds.Tables[0].Rows[i]["AttendanceStatus"];
                                gvAttendance.Rows[i].Cells[10].Value = ds.Tables[0].Rows[i]["WorkedHalfTime"];
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SearchDPT_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSDate.Text = Convert.ToDateTime(SearchDPT.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDate, LblSDate, 0);
                LblSDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSDate);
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
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtSDate.Text != "")
                {
                    if (TxtSDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSDate.Text);
                        TxtSDate.Clear();
                        TxtSDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text.Length == 10)
                {
                    GrdSAttendance.Rows.Clear();
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Select Distinct AttendanceDate From Tbl_Attendance Where AttendanceDate='" + Convert.ToDateTime(TxtSDate.Text).ToString("dd/MMM/yyyy") + "'", con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            GrdSAttendance.Rows.Add();
                            GrdSAttendance.Rows[row].Cells[0].Value = Convert.ToDateTime(TheReader["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                            row += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text.Length == 10)
                {
                    GrdSAttendance.Rows.Clear();
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Select Distinct AttendanceDate From Tbl_Attendance Where AttendanceDate='" + Convert.ToDateTime(TxtSDate.Text).ToString("dd/MMM/yyyy") + "' order by AttendanceDate Desc", con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            GrdSAttendance.Rows.Add();
                            GrdSAttendance.Rows[row].Cells[0].Value = Convert.ToDateTime(TheReader["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                            row += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Date,String Type)
        {
            GrdSAttendance.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BlayerObj.SelectAttendance(Date, Type,"","");
            //DataSet ds = new DataSet();
            //ds = BlayerObj.ShowAttendanceDetails(Date);

            //DtDetail = ds.Tables[1];

            gvAttendance.Rows.Clear();

            for (int i = 0; i <= SelectDtData.Rows.Count-1; i++)
            {
                gvAttendance.Rows.Add();
                gvAttendance.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"];
                gvAttendance.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["EmployeeName"];
                gvAttendance.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["FirstInTime"];
                gvAttendance.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["LastOutTime"];
                gvAttendance.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["WorkingHours"];
                gvAttendance.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["LateCount"];
                gvAttendance.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["LateMinute"];

                if ((Convert.ToString(SelectDtData.Rows[i]["FirstInTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["LastOutTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["WorkingHours"]) == ""))
                {
                    gvAttendance.Rows[i].Cells[8].Value = "User";
                }
                else
                {
                    gvAttendance.Rows[i].Cells[8].Value = "System";
                }
                gvAttendance.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["AttendanceStatus"];
                gvAttendance.Rows[i].Cells[10].Value = SelectDtData.Rows[i]["WorkedHalfTime"];
                gvAttendance.Rows[i].Cells[11].Value = SelectDtData.Rows[i]["LessThen8HrsWorked"];
            }
        }

        private void FrmAttendanceTemp_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSAttendance_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
           
        }

        private void gvAttendance_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (Convert.ToString(gvAttendance.Rows[e.RowIndex].Cells[8].Value) == "User")
                //{
                //    string StrInTime = "", StrOutTime = "";

                //    StrInTime = Convert.ToString(gvAttendance.Rows[e.RowIndex].Cells[2].Value);
                //    StrOutTime = Convert.ToString(gvAttendance.Rows[e.RowIndex].Cells[3].Value);

                //    if ((StrInTime != "") && (StrOutTime != ""))
                //    {

                //        DateTime dt1 = DateTime.ParseExact(StrOutTime, "HH:mm:ss", new DateTimeFormatInfo());
                //        DateTime dt2 = DateTime.ParseExact(StrInTime, "HH:mm:ss", new DateTimeFormatInfo());
                //        TimeSpan ts1 = dt1.Subtract(dt2);
                //        gvAttendance.Rows[e.RowIndex].Cells[4].Value = ts1.ToString();
                //    }
                //}
                //if (TxtDate.Text != "")
                //{
                //    int A = Convert.ToInt16(gvAttendance.Rows.Count);
                //    for (int j = 0; j < gvAttendance.Rows.Count - 1; j++)
                //    {
                //        string emp = Convert.ToString(gvAttendance.Rows[j].Cells[0].Value);
                //        if (emp != "")
                //        {
                //            string GDATE = Convert.ToDateTime(TxtDate.Text).ToString("yyyy-MM-dd");
                //            DataTable dt = new DataTable();
                //            DataTable SelectDtData = new DataTable();
                //            if (Convert.ToString(gvAttendance.Rows[j].Cells[2].Value) == "")
                //            {
                //                gvAttendance.Rows[j].Cells[9].Value = "Absent";
                //            }
                //            else
                //            {
                //                gvAttendance.Rows[j].Cells[9].Value = "Present";
                //            }
                //            SelectDtData = BL.SelectAttendancePresent("Atstatus", Convert.ToString(gvAttendance.Rows[j].Cells[0].Value), GDATE);
                //            for (int i = 0; i < SelectDtData.Rows.Count; i++)
                //            {
                //                gvAttendance.Rows[j].Cells[9].Value = "Present";
                //            }
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void gvAttendance_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            //if (Convert.ToString(gvAttendance.Rows[e.RowIndex].Cells[8].Value) == "User")
            //{
            //    string StrInTime = "", StrOutTime = "";

            //    StrInTime = Convert.ToString(gvAttendance.Rows[e.RowIndex].Cells[2].Value);
            //    StrOutTime = Convert.ToString(gvAttendance.Rows[e.RowIndex].Cells[3].Value);

            //    if ((StrInTime != "") && (StrOutTime != ""))
            //    {

            //        DateTime dt1 = DateTime.ParseExact(StrOutTime, "HH:mm:ss", new DateTimeFormatInfo());
            //        DateTime dt2 = DateTime.ParseExact(StrInTime, "HH:mm:ss", new DateTimeFormatInfo());
            //        TimeSpan ts1 = dt1.Subtract(dt2);
            //        gvAttendance.Rows[e.RowIndex].Cells[4].Value = ts1.ToString();
            //    }
            //}
            //if (TxtDate.Text != "")
            //{
            //    int B = GrdSAttendance.Rows.Count;
            //    string A = StrAction;
            //    for (int j = 0; j <= gvAttendance.Rows.Count - 1; j++)
            //    {
            //        if (Convert.ToString(gvAttendance.Rows[j].Cells[2].Value) == "")
            //        {
            //            gvAttendance.Rows[j].Cells[9].Value = "Absent";
            //        }
            //        else
            //        {
            //            gvAttendance.Rows[j].Cells[9].Value = "Present";
            //        }

            //        string emp = Convert.ToString(gvAttendance.Rows[j].Cells[0].Value);
            //        if (emp != "")
            //        {
            //            string GDATE = Convert.ToDateTime(TxtDate.Text).ToString("yyyy-MM-dd");
            //            DataTable dt = new DataTable();
            //            DataTable SelectDtData = new DataTable();
            //            SelectDtData = BL.SelectAttendancePresent("Atstatus", emp, GDATE);
            //            for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //            {
            //                gvAttendance.Rows[j].Cells[9].Value = "Present";
            //            }
            //            String Present = SW.SWGet_Name("Present", "Tbl_EmployeeMaster", "EmployeeCode", emp);
            //            if (Present == "1")
            //            {
            //                gvAttendance.Rows[j].Cells[9].Value = "Present";
            //                gvAttendance.Rows[j].Cells[10].Value = "Full Time";
            //            }
            //        }
            //    }
            //}
        }
        private void gvAttendance_Validated(object sender, EventArgs e)
        {
           
            //for (int j = 0; j < gvAttendance.Rows.Count - 1; j++)
            //{
            //    if (Convert.ToString(gvAttendance.Rows[j].Cells[2].Value) == "")
            //    {
            //        gvAttendance.Rows[j].Cells[9].Value = "Absent";
            //    }
            //    else
            //    {
            //        gvAttendance.Rows[j].Cells[9].Value = "Present";
            //    }
            //    string emp = Convert.ToString(gvAttendance.Rows[j].Cells[0].Value);
            //    if (emp != "")
            //    {
            //        string GDATE = Convert.ToDateTime(TxtDate.Text).ToString("yyyy-MM-dd");
            //        DataTable dt = new DataTable();
            //        DataTable SelectDtData = new DataTable();
            //        SelectDtData = BL.SelectAttendancePresent("Atstatus", emp, GDATE);
            //        for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //        {
            //            gvAttendance.Rows[j].Cells[9].Value = "Present";
            //        }


            //    }
            //}
        }

        private void gvAttendance_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            //int A = Convert.ToInt16(gvAttendance.Rows.Count);
            //for (int j = 0; j < gvAttendance.Rows.Count - 1; j++)
            //{
            //    if (Convert.ToString(gvAttendance.Rows[j].Cells[2].Value) == "")
            //    {
            //        gvAttendance.Rows[j].Cells[9].Value = "Absent";
            //    }
            //    else
            //    {
            //        gvAttendance.Rows[j].Cells[9].Value = "Present";
            //    }
            //}
        }

        private void dpkAttendanceDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDate.Text.Length == 10)
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy")) == false)
                        {
                            TxtDate.Text = "";
                            TxtDate.Focus();
                        }
                        else
                        {
                            DataSet ds = new DataSet();
                            ds = BlayerObj.ShowAttendanceDetailsTemp(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"));

                            gvAttendance.Rows.Clear();
                            DtDetail = ds.Tables[1];

                            for (int i = 0; i <= ds.Tables[0].Rows.Count - 1; i++)
                            {
                                // gvAttendance.DataSource = ds.Tables[0];
                                gvAttendance.Rows.Add();
                                gvAttendance.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["EmployeeCode"];
                                gvAttendance.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["EmployeeName"];
                                if (Convert.ToString(ds.Tables[0].Rows[i]["InTime"].ToString()) == "")
                                {
                                    gvAttendance.Rows[i].Cells[2].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["InTime"].ToString().Substring(0, 5);
                                }
                                if (Convert.ToString(ds.Tables[0].Rows[i]["OutTime"].ToString()) == "")
                                {
                                    gvAttendance.Rows[i].Cells[3].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["OutTime"].ToString().Substring(0, 5);
                                }
                                if (Convert.ToString(ds.Tables[0].Rows[i]["InOutworkedTIme"]) == "00:00:00.0000000")
                                {
                                    gvAttendance.Rows[i].Cells[4].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["InOutworkedTIme"].ToString().Substring(0, 5);
                                }
                                if (Convert.ToString(ds.Tables[0].Rows[i]["LateCount"]) == "0")
                                {
                                    gvAttendance.Rows[i].Cells[5].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["LateCount"];
                                }
                                gvAttendance.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["LateMin"];
                                if (Convert.ToString(ds.Tables[0].Rows[i]["LessThen8Hrs"]) == "00:00:00")
                                {
                                    gvAttendance.Rows[i].Cells[11].Value = "";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[11].Value = ds.Tables[0].Rows[i]["LessThen8Hrs"].ToString().Substring(0, 5);
                                }

                                if ((ds.Tables[0].Rows[i]["InTime"].ToString() == "") && (ds.Tables[0].Rows[i]["OutTime"].ToString() == "") && (ds.Tables[0].Rows[i]["InOutworkedTIme"].ToString() == ""))
                                {
                                    gvAttendance.Rows[i].Cells[8].Value = "User";
                                }
                                else
                                {
                                    gvAttendance.Rows[i].Cells[8].Value = "System";

                                }
                                gvAttendance.Rows[i].Cells[9].Value = ds.Tables[0].Rows[i]["AttendanceStatus"];
                                gvAttendance.Rows[i].Cells[10].Value = ds.Tables[0].Rows[i]["WorkedHalfTime"];
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }  
    }
}
