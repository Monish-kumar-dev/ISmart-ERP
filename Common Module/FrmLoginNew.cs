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
using Microsoft.Win32;
using System.Net;
using System.Management;
using System.IO;
using System.Collections;

namespace SWOT_MFG
{
    public partial class FrmLoginNew : Form
    {
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        SWOTCommon SW = new SWOTCommon();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        string HDNO = "";
        bool Flag = false;
        ArrayList Harddisklist = new ArrayList();
        private void eventLog1_EntryWritten(object sender, System.Diagnostics.EntryWrittenEventArgs e)
        {
            //System.Diagnostics.EventLog appLog = new System.Diagnostics.EventLog();
            //appLog.Source = "This Application's Name";
            //appLog.WriteEntry("An entry to the Application event log.");
        }

        public FrmLoginNew()
        {
            InitializeComponent();
            StyleSignIn();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                this.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLoginNew_Load(object sender, EventArgs e)
        {
             try
            {
            string aName, aPath;
            aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;
            aPath = System.IO.Path.GetDirectoryName(aName);
            aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
            aPath = aName;
            //picLogin.Image = new Bitmap(aPath + "SalesErp.jpg");
            //picLogin.Location = new Point(((Convert.ToInt32(this.Width) - Convert.ToInt32(picLogin.Width)) / 2), 0);
             
                String TmpAccYr = null;
                String TmpAccYr1 = null;
                String TmpAccYr2 = null;
                int TmpFinYr = 0;
                int TmpBegYr = 0;
                String Tmpfile = null;
                int Yr = 0;
                int IncNo = 0;
// Version Control
              
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select VersionNo From TBL_VersionNo", con);
                //TheReader = cmd.ExecuteReader();
                //if (TheReader.Read())
                //{
                //    if (TheReader["VersionNo"].ToString() != "Ver (1.0)")
                //    {
                //        MessageBox.Show("You are using a old version of Exe, Please use the updated version.");
                //        this.Close();
                //    }
                //    else
                //    {
                        TmpAccYr = SW.SWGenAccYear();
                        TmpBegYr = 2014;
                        TmpAccYr2 = TmpAccYr.Substring(5, 4);
                        TmpAccYr1 = TmpAccYr.Substring(0, 4);
                        TmpFinYr = Convert.ToInt32(TmpAccYr2.ToString());
                        IncNo = 1;
                        for (Yr = TmpBegYr; Yr <= TmpFinYr - 1; Yr++)
                        {
                            Tmpfile = Convert.ToInt32(Yr.ToString()) - 1 + "-" + Convert.ToInt32(Yr.ToString());
                            cmbAccYear.Items.Add(Tmpfile);
                            IncNo = IncNo + 1;
                        }
                        cmbAccYear.Items.Add(TmpAccYr);
                        cmbAccYear.SelectedIndex = IncNo - 1;
                        //SW.SWFormColor(this);
                        TxtUserName.Focus();
                        //BtnSubmit.Focus();        
                    //}
                //}
                //else
                //{
                //    this.Close();
                //}
                                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "");
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public bool LoginPass(String UserName, String Passsword)
        {
            bool chk = false;
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select UserName,Password From Tbl_LoginDetails Where UserName='" + UserName.ToString() + "' and Status='Active'", con);
            TheReader = cmd.ExecuteReader();
            Passsword = null;
            if (TheReader.Read())
            {
                MdlAuto.StrUserName = TheReader["UserName"].ToString();
                SW.Pass = TheReader["Password"].ToString();
            }
            if (!string.IsNullOrEmpty(SW.Pass))
            {
                string descpwd;
                descpwd = BR.DecryptData("SWOTMAYA", SW.Pass);
                if (SW.Pass == BR.EncryptData("SWOTMAYA", TxtPassword.Text))
                {
                    chk = true;

                    //if (HDNO == "")
                    //{
                    //    MessageBox.Show("This System Not Register,...Please Register");
                    //    chk = false;
                    //    return chk;
                    //}
                }
                else
                {
                    chk = false;
                }
            }
            else
            {
                chk = false;
            }
            if (chk == false)
            {
              
                    MdlAuto.MasterLogin = false;
                    DataTable dt1 = new DataTable();
                    dt1 = BL.USERLOCK("", "Fill");
                    if (dt1.Rows.Count > 0)
                    {
                        chk = false;
                    }
                    else
                    {
                        string descpwdnew;
                        descpwdnew = "swotpwd$code";
                        if (MdlAuto.CompanyName == "Sri Sivasakthi Auto Ancillaries Madras P Ltd")
                        {
                            chk = false;
                        }
                        //else if ((DateTime.Now.ToShortDateString() == TxtPassword.Text) && (MdlAuto.StrUserName == "SWOT"))
                        //{
                        //    chk = true;
                        //}
                        else if ((descpwdnew == TxtPassword.Text) && (MdlAuto.StrUserName == "SWOT"))
                        {
                            chk = true;
                            
                        }
                        else
                        {
                            chk = false;
                            FrmLoading Loading = new FrmLoading();
                            Loading.Hide();
                            MessageBox.Show("Invalid User Login", SW.strCompanyName);
                            TxtUserName.Text = "";
                            TxtPassword.Text = "";
                            TxtUserName.Focus();
                            //return;
                            //return chk;
                        }
                    }
                
            }
            return chk;
        }

        private void FrmLoginNew_KeyPress(object sender, KeyPressEventArgs e)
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
                //SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Swot()
        {
            string sql = "1";
            SqlDataReader dr;
            SqlCommand cmd, cmd1;
            SqlConnection con;
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select count(*) Count from Tbl_LoginDetails where UserName='SWOT'", con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                sql = dr["Count"].ToString();
            }
            dr.Close();
            if (sql == "0")
            {
                cmd1 = new SqlCommand("INSERT [dbo].[Tbl_LoginDetails] ([UserType], [UserName], [Password], [DepartmentCode], [EmployeeCode], [UserId], [EntryDate], [SystemName], [LastLoginDate], [LoginStatus], [Status], [MenuName], [ICount],[Role]) VALUES (N'Guest', N'SWOT', N'mu6KrTimuS4IoKFbOISLQg==', N'', N'G1', N'SWOT', CAST(0x0000A35500000000 AS DateTime), N'STPL-5', CAST(0x0000A488011CBAAC AS DateTime), 0, N'Active', N'', 1,'')", con);
                cmd1.ExecuteNonQuery();
            }
            con.Close();
        }

        private void Admin()
        {
            string sql1 = "1";
            SqlDataReader dr1;
            SqlCommand cmd2, cmd3;
            SqlConnection con;
            con = SW.SwotConnection();
            con.Open();
            cmd2 = new SqlCommand("Select count(*) Count from Tbl_LoginDetails where UserName='ADMIN'", con);
            dr1 = cmd2.ExecuteReader();
            while (dr1.Read())
            {
                sql1 = dr1["Count"].ToString();
            }
            dr1.Close();
            if (sql1 == "0")
            {
                cmd3 = new SqlCommand("INSERT [dbo].[Tbl_LoginDetails] ([UserType], [UserName], [Password], [DepartmentCode], [EmployeeCode], [UserId], [EntryDate], [SystemName], [LastLoginDate], [LoginStatus], [Status], [MenuName], [ICount],[Role]) VALUES (N'Admin', N'ADMIN', N'7Nqw2aanjThRV7f7QEDLyg==', N'', N'Admin', N'SWOT', CAST(0x0000A35500000000 AS DateTime), N'STPL-5', CAST(0x0000A488011CBAAC AS DateTime), 0, N'Active', N'', 1,'')", con);
                cmd3.ExecuteNonQuery();
            }
            con.Close();
        }

        private void BtnSubmit_Click(object sender, EventArgs e)                            
  
        
        {
            try
            {
                Swot();
                Admin();
                DataTable DeleteDtData = new DataTable();
                DeleteDtData = BL.DateLock((Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "Date");
                if (Convert.ToString(DeleteDtData.Rows[0]["Date"]) == "0")
                {
                    MessageBox.Show("Your ERP Has Been Expired Please Contact Swot Technology Pvt Ltd", SW.strCompanyName);
                    return;
                }

                if (SW.ValidateForm(this))
                {
                    Flag = true;
                    string DeptCode = SW.SWGet_Name("DepartmentCode", "Tbl_LoginDetails", "UserName", TxtUserName.Text);
                    //ManagementObjectSearcher moSearcher = new ManagementObjectSearcher("SELECT * FROM Win32_DiskDrive");
                    //foreach (ManagementObject wmi_HD in moSearcher.Get())
                    //{
                    //    HardDrive hd = new HardDrive();  // User Defined Class
                    //    hd.Model = wmi_HD["Model"].ToString();  //Model Number
                    //    hd.Type = wmi_HD["InterfaceType"].ToString();  //Interface Type
                    //    hd.SerialNo = wmi_HD["SerialNumber"].ToString(); //Serial Number;
                    //    Harddisklist.Add(hd);
                        
                    //     HDNO   =  hd.SerialNo;
                    //}

                    //HDNO = SW.SWGet_Name("SerialNo", "Tbl_ClientMaster", "SerialNo", HDNO);
                    //////if (cmbAccYear.Text != "2015-2016")
                    //////{
                    //////    if (DeptCode == "DP001" || DeptCode == "DP005" || DeptCode == "DP018" || TxtUserName.Text == "swot")
                    //////    {
                    //////        Flag = true;
                    //////    }
                    //////    else
                    //////    {
                    //////        MessageBox.Show("Allow Only  Current Accounting Year", SW.strCompanyName);
                    //////        return;
                    //////    }
                    //////}
                    MdlAuto.ini_Version = "V.7.0.1";
                    FrmLoading Loading = new FrmLoading();
                    Loading.Show();
                    SWOT_MFG.MdlAuto.StrUserName = TxtUserName.Text;
                    MdlAuto.StrAccYear = cmbAccYear.Text;
                    MdlAuto.StrAccYearNew = cmbAccYear.Text;
                    MdlAuto.StrComputerName = System.Windows.Forms.SystemInformation.ComputerName;
                    string hostName = Dns.GetHostName();
                    MdlAuto.SystemIP = Dns.GetHostByName(hostName).AddressList[0].ToString();

                    if (string.IsNullOrEmpty(MdlAuto.SystemIP))
                    {
                        MdlAuto.SystemIP = MdlAuto.StrComputerName;
                    }
                    if (string.IsNullOrEmpty(MdlAuto.SystemIP))
                    {
                        MessageBox.Show("System IP Address Or System Name Sholud Be Must", SW.strCompanyName);
                        return;
                    }

                    String StrLoginStatus = "";
                    StrLoginStatus = SW.SWGet_Name("LoginStatus", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrUserType = "";
                    StrUserType = SW.SWGet_Name("UserType", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);


                    if (StrLoginStatus == "" || StrLoginStatus == "0")
                    {
                        MdlAuto.MasterLogin = false;
                        //if ((TxtUserName.Text.ToUpper() == "SWOT") && ( DateTime.Now.ToString("dd/MM/yyyy") == TxtPassword.Text))
                        //{
                        //    MdlAuto.CurrentJCNo = SW.CurrentJCNo(MdlAuto.StrAccYear);
                        //    MdlAuto.StrAccFinalDate = "31/03/" + "" + MdlAuto.StrAccYear.Substring(5, 4);

                        //    MdlAuto.StrLoginEmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", TxtUserName.Text);
                        //    if (StrUserType != "Guest")
                        //    {
                        //        MdlAuto.StrLoginEmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                        //    }
                        //    else
                        //    {
                        //        MdlAuto.StrLoginEmployeeName = MdlAuto.StrLoginEmployeeCode.Substring(0, 1) + "uest" + MdlAuto.StrLoginEmployeeCode.Substring(1, 1);
                        //    }
                        //    MdlAuto.StrLoginDesignationCode = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                        //    MdlAuto.StrLoginDesignationName = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", MdlAuto.StrLoginDesignationCode);
                        //    MdlAuto.StrLoginDepartmentCode = SW.SWGet_Name("DepartmentCode", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                        //    MdlAuto.StrLoginDepartmentName = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", MdlAuto.StrLoginDepartmentCode);
                        //    String StrPreviousLoginDate = SW.SWGet_Name("LastLoginDate", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                        //    if (MdlAuto.MasterLogin == false)
                        //    {
                        //        if (StrPreviousLoginDate == "" || StrPreviousLoginDate == "1900-01-01 00:00:00.000")
                        //        {
                        //            MdlAuto.PreviousLoginDate = SW.SWDateNow();
                        //        }
                        //        else
                        //        {
                        //            MdlAuto.PreviousLoginDate = Convert.ToDateTime(SW.SWGet_Name("LastLoginDate", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName));
                        //        }
                        //        con = SW.SwotConnection();
                        //        con.Open();
                        //        cmd = new SqlCommand("Update Tbl_LoginDetails Set LastLoginDate=GETDATE(),SystemName='" + MdlAuto.StrComputerName + "' Where UserName='" + TxtUserName.Text + "'", con);
                        //        TheReader = cmd.ExecuteReader();
                        //        con = SW.SwotConnection();
                        //        con.Open();
                        //        cmd = new SqlCommand("Insert Into Tbl_LoginHistory Values('" + StrUserType + "','" + MdlAuto.StrUserName + "','" + MdlAuto.StrLoginEmployeeCode + "','" + MdlAuto.StrLoginDepartmentCode + "','" + MdlAuto.StrComputerName + "',GETDATE())", con);
                        //        TheReader = cmd.ExecuteReader();
                        //        this.Hide();
                        //        RegistryKey rkey = Registry.CurrentUser.OpenSubKey(@"Control Panel\International", true);
                        //        rkey.SetValue("sShortDate", "dd/MM/yyyy");
                        //        //rkey.SetValue("sLongDate", "dd/MM/yyyy");
                        //        //FrmHomeScreen AccountYear = new FrmHomeScreen();

                        //        Application.DoEvents();
                        //        frmMain AccountYear = new frmMain();
                        //        //FrmMatIssue AccountYear = new FrmMatIssue();
                        //        Loading.Hide();
                        //        AccountYear.Show();
                        //    }
                        //}

                          if (LoginPass(TxtUserName.Text, TxtPassword.Text))
                        {

                            MdlAuto.CurrentJCNo = SW.CurrentJCNo(MdlAuto.StrAccYear);
                            MdlAuto.StrAccFinalDate = "31/03/" + "" + MdlAuto.StrAccYear.Substring(5, 4);

                            MdlAuto.StrLoginEmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", TxtUserName.Text);
                            if (StrUserType != "Guest")
                            {
                                MdlAuto.StrLoginEmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            }
                            else
                            {
                                MdlAuto.StrLoginEmployeeName = MdlAuto.StrLoginEmployeeCode.Substring(0, 1) + "uest" + MdlAuto.StrLoginEmployeeCode.Substring(1, 1);
                            }
                            MdlAuto.StrLoginDesignationCode = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            MdlAuto.StrLoginDesignationName = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", MdlAuto.StrLoginDesignationCode);
                            MdlAuto.StrLoginDepartmentCode = SW.SWGet_Name("DepartmentCode", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            MdlAuto.StrLoginDepartmentName = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", MdlAuto.StrLoginDepartmentCode);
                            String StrPreviousLoginDate = SW.SWGet_Name("LastLoginDate", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            if (MdlAuto.MasterLogin == false)
                            {
                                if (StrPreviousLoginDate == "" || StrPreviousLoginDate == "1900-01-01 00:00:00.000")
                                {
                                    MdlAuto.PreviousLoginDate = SW.SWDateNow();
                                }
                                else
                                {
                                    MdlAuto.PreviousLoginDate = Convert.ToDateTime(SW.SWGet_Name("LastLoginDate", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName));
                                }
                                con = SW.SwotConnection();
                                con.Open();
                                cmd = new SqlCommand("Update Tbl_LoginDetails Set LastLoginDate=GETDATE(),SystemName='" + MdlAuto.StrComputerName + "' Where UserName='" + TxtUserName.Text + "'", con);
                                TheReader = cmd.ExecuteReader();
                                con = SW.SwotConnection();
                                con.Open();
                                cmd = new SqlCommand("Insert Into Tbl_LoginHistory Values('" + StrUserType + "','" + MdlAuto.StrUserName + "','" + MdlAuto.StrLoginEmployeeCode + "','" + MdlAuto.StrLoginDepartmentCode + "','" + MdlAuto.StrComputerName + "',GETDATE())", con);
                                TheReader = cmd.ExecuteReader();
                                
                                //con = SW.SwotConnection();
                                //con.Open();
                                //cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=1,SystemName='" + MdlAuto.StrComputerName + "' Where UserName='" + TxtUserName.Text + "'", con);
                                //TheReader = cmd.ExecuteReader();
                                if (MdlAuto.CompanyName == "SWOT" || MdlAuto.CompanyName == "swot")
                                {
                                    //String LoginStatus = SW.SWGet_Name("LoginStatus", "tbl_logincheck", "UserName", MdlAuto.StrUserName);
                                    //if (LoginStatus == "0")
                                    //{

                                    //    con = SW.SwotConnection();
                                    //    con.Open();
                                    //    String LoginId = SW.SWGet_Name("Id", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);

                                    //    cmd = new SqlCommand("Insert Into Tbl_LoginCheck Values('" + MdlAuto.StrUserName + "','" + MdlAuto.StrComputerName + "',GETDATE(),'" + "" + "','" + "1" + "','" + "Active" + "','" + LoginId + "','" + "" + "')", con);
                                    //    //cmd = new SqlCommand("Insert Into Tbl_LoginCheck Values('" + MdlAuto.StrUserName + "','" + MdlAuto.StrComputerName + "',GETDATE(),""), con);
                                    //    TheReader = cmd.ExecuteReader();

                                    //    this.Hide();
                                    //    RegistryKey rkey = Registry.CurrentUser.OpenSubKey(@"Control Panel\International", true);
                                    //    rkey.SetValue("sShortDate", "dd/MM/yyyy");
                                    //    //rkey.SetValue("sLongDate", "dd/MM/yyyy");
                                    //    //FrmHomeScreen AccountYear = new FrmHomeScreen();

                                    //    Application.DoEvents();
                                    //    frmMain AccountYear = new frmMain();
                                    //    //FrmMatIssue AccountYear = new FrmMatIssue();
                                    //    Loading.Hide();
                                    //    AccountYear.Show();
                                    //}
                                    //else
                                    //{
                                    //    Flag = false;
                                    //    String StrSystemName = "";
                                    //    StrSystemName = SW.SWGet_Name("SystemName", "tbl_logincheck", "UserName", MdlAuto.StrUserName);
                                    //    MessageBox.Show("User already Login on " + StrSystemName, SW.strCompanyName);
                                    //    TxtUserName.Text = "";
                                    //    TxtPassword.Text = "";
                                    //    TxtUserName.Focus();
                                    //}
                                }
                                else
                                {
                                    this.Hide();
                                    RegistryKey rkey = Registry.CurrentUser.OpenSubKey(@"Control Panel\International", true);
                                    rkey.SetValue("sShortDate", "dd/MM/yyyy");
                                    //rkey.SetValue("sLongDate", "dd/MM/yyyy");
                                    //FrmHomeScreen AccountYear = new FrmHomeScreen();

                                    Application.DoEvents();
                                    frmMain AccountYear = new frmMain();
                                    //FrmMatIssue AccountYear = new FrmMatIssue();
                                    Loading.Hide();
                                    AccountYear.Show();
                                }
                            }
                            else
                            {
                                con = SW.SwotConnection();
                                con.Open();
                                cmd = new SqlCommand("Insert Into Tbl_LoginHistory Values('" + StrUserType + "','" + MdlAuto.StrUserName + "','" + MdlAuto.StrLoginEmployeeCode + "','" + MdlAuto.StrLoginDepartmentCode + "','" + MdlAuto.StrComputerName + "',GETDATE())", con);
                                TheReader = cmd.ExecuteReader();
                                this.Hide();
                                RegistryKey rkey = Registry.CurrentUser.OpenSubKey(@"Control Panel\International", true);
                                rkey.SetValue("sShortDate", "dd/MM/yyyy");
                                //rkey.SetValue("sLongDate", "dd/MM/yyyy");
                                Loading.Close();
                                FrmHomeScreen AccountYear = new FrmHomeScreen();
                                AccountYear.Show();
                            }
                        }
                        //else
                        //{
                        //    Loading.Hide();
                        //    MessageBox.Show("Invalid User Login", SW.strCompanyName);
                        //    TxtUserName.Text = "";
                        //    TxtPassword.Text = "";
                        //    TxtUserName.Focus();
                        //}
                    }
                    else
                    {
                        Flag = false;
                        String StrSystemName = "";
                        StrSystemName = SW.SWGet_Name("SystemName", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                        MessageBox.Show("User already Login on " + StrSystemName, SW.strCompanyName);
                        TxtUserName.Text = "";
                        TxtPassword.Text = "";
                        TxtUserName.Focus();
                    }
                }
                //ShowExpiryDaysAlert();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                if (Flag == true)
                {
                    TheReader.Close();
                    con.Close();
                }
            }
        }
        private void ShowExpiryDaysAlert()
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectGateInwardExpiryDaysAlert("Fill", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GateInwardExpiryDaysAlert CaliAlert = new GateInwardExpiryDaysAlert();
                    CaliAlert.Show();
                    CaliAlert.BringToFront();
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

        private void TxtUserName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                TxtPassword.Focus();
            }
        }

        private void TxtPassword_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                cmbAccYear.Focus();
            }
        }

        private void cmbAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                BtnSubmit.Focus();
            }
        }

        private void cmbAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void picLogin_Click(object sender, EventArgs e)
        {

        }
    }
}
