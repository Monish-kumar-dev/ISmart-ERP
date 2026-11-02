using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmPunchChangeDetails : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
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

        public FrmPunchChangeDetails()
        {
            InitializeComponent();
          
        }
        public void LoadReport(string AttendanceDate)
        {
            try
            {



                GrdEmployee.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
             
                
                    int j = 0;
                    dt = BL.SelectEmpdetails("BtnProcess", TxtEmployeeDate.Text);                  
                    if (dt.Rows.Count > 0)
                    {

                        GrdEmployee[0, 0] = "SI No";
                        GrdEmployee[0, 1] = "Attendance Date";
                        GrdEmployee[0, 2] = "Employee Code";
                        GrdEmployee[0, 3] = "Attendance Time";
                        GrdEmployee[0, 4] = "InOut Flag ";
                        GrdEmployee[0, 5] = "User Id";
                        GrdEmployee[0, 6] = "Entry DateTime";
                        GrdEmployee[0, 7] = "Employee Name";

                        GrdEmployee.OutlineCol = 0;
                        GrdEmployee.set_ColWidth(0, 50);
                        GrdEmployee.set_ColWidth(1, 200);
                        GrdEmployee.set_ColWidth(2, 100);
                        GrdEmployee.set_ColWidth(3, 100);
                        GrdEmployee.set_ColWidth(4, 100);
                        GrdEmployee.set_ColWidth(5, 150);
                        GrdEmployee.set_ColWidth(6, 100);
                        GrdEmployee.set_ColWidth(7, 100);
                       
                        
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            GrdEmployee.Rows = GrdEmployee.Rows + 1;
                           // GrdEmployee[i, 1] = dt.Rows[i - 1]["AttendanceDate"].ToString();
                            GrdEmployee[i, 1] = dt.Rows[i - 1]["Attendance Date"].ToString();
                            GrdEmployee[i, 2] = dt.Rows[i - 1]["EmployeeCode"].ToString();
                            GrdEmployee[i, 3] = dt.Rows[i - 1]["AttendanceTime"].ToString();
                            GrdEmployee[i, 4] = dt.Rows[i - 1]["INOutFlag"].ToString();
                            GrdEmployee[i, 5] = dt.Rows[i - 1]["UserId"].ToString();
                            GrdEmployee[i, 6] = dt.Rows[i - 1]["EntryDatetime"].ToString();
                            GrdEmployee[i, 7] = dt.Rows[i - 1]["EmployeeName"].ToString();
                            //GrdEmployee[i, 8] = dt.Rows[i - 1]["JobIniQty"].ToString();
                            //GrdEmployee[i, 9] = dt.Rows[i - 1]["prodQty"].ToString();
                            //GrdProdSchSum[i, 10] = dt.Rows[i - 1]["RejectQty"].ToString();
                            //GrdProdSchSum[i, 11] = dt.Rows[i - 1]["ReWorkQty"].ToString();

                            j++;



                        }


                        SW.SWRowHeaderNocomp(GrdEmployee);

                    }
                }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtEffectiveDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtEmployeeDate);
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

        private void TxtEffectiveDate_Leave(object sender, EventArgs e)
        {
            try
            {
              //  LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffectiveDate_Enter(object sender, EventArgs e)
        {
            try
            {
             //   LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEmployeeDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport(TxtEmployeeDate.Text);
        }

        private void FrmEmployeeDetails_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void FrmEmployeeDetails_FormClosing(object sender, FormClosingEventArgs e)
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
                //BtnCancel_Click("Cancel", e);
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {

            TxtEmployeeDate.Clear();
            GrdEmployee.Rows = 1;
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdEmployee.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

    }
}
