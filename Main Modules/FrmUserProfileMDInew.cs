using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Configuration;
using System.Net.Mail;
using System.Net.Sockets;
using System.IO;
using System.Net;
using System.Xml;
using System.Timers;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmUserProfileMDInew : Form
    {
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        FrmLoanRequest LoanRequest = new FrmLoanRequest();
        FrmResignationForm Resignation = new FrmResignationForm();
        FrmLeaveRequestEmp LeaveRequestEmp = new FrmLeaveRequestEmp();
       // FrmRepNew Repnew = new FrmRepNew();
        FrmReport Report = new FrmReport();
        FrmRepNew RepNew = new FrmRepNew();
        FrmPaySlip PaySlip = new FrmPaySlip();
   
        FrmPermissionRequestEmp PermissionRequestEmp = new FrmPermissionRequestEmp();

        public FrmUserProfileMDInew()
        {
            InitializeComponent();
            SW.Readinifile();
            ToolLblVer.Text = MdlAuto.ini_Version;
            ToolLblRel.Text = MdlAuto.ini_Release;
        }

      
               

        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
    int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet, string AccountYear)
        {
            MdlAuto.StrReportVar = ReportVar;
            MdlAuto.StrTbName = TbName;
            MdlAuto.StrRptName = RptName;
            MdlAuto.StrRptName1 = RptName1;
            MdlAuto.StrKeyFld = KeyFld;
            MdlAuto.StrKeyFldDescription = KeyFldDescription;
            MdlAuto.StrKeyName = KeyName;
            MdlAuto.StrKeyNameDescription = KeyNameDescription;
            MdlAuto.intKeyType = KeyType;
            MdlAuto.StrDateFld = DateFld;
            MdlAuto.intOptDt = OptDt;
            MdlAuto.intOptBas = OptBas;
            MdlAuto.intDiffRpt = DiffRpt;
            MdlAuto.strBaseFld = BaseFld;
            MdlAuto.strBaseDescription = BaseDescription;
            MdlAuto.strBaseName = BaseName;
            MdlAuto.strBaseNamedescription = BaseNamedescription;
            MdlAuto.intBaseType = BaseType;
            MdlAuto.Strtitle = Rpttitle;
            MdlAuto.intOptBet = OptBet;
            MdlAuto.StrRptAccYear = AccountYear;
        }
        private void ControlsMin()
        {
            LoanRequest.Hide();
            LeaveRequestEmp.Hide();
            Resignation.Hide();
            PaySlip.Hide();
        }

        private void LoadIcons()
        {
            try
            {
                string aPath = null;
                string aName = null;

                aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

                aPath = System.IO.Path.GetDirectoryName(aName);
                aName = aPath.Replace("\\bin\\Debug", "\\Resources\\MenuIcons\\");
                aPath = aName;
                //*** Loading Master Tab Icons
                for (int i = 0; i <= RbnPurchase.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnPurchase.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) 
                        {
                            try
                            {
                                string name = RbnPurchase.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnPurchase.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception)
                            {
                                //Do Nothing
                            }
                        }

                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                        {
                            try
                            {
                                string name = RbnPurchase.Tabs[i].Groups[0].Items[j].Name;
                                name = name.Substring(4, name.Length - 4);
                                RbnPurchase.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception)
                            {
                                //Do Nothing
                            }
                        }
                    }
                }
                //if (MdlAuto.MasterLogin == false)
                //{
                //    SendData();
                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void FrmPurchaseMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "UserProfile -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance =( RbnPurchase.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblVer.Text = LblVer.Text = MdlAuto.ini_Version;
            lblBuildDate.Text = MdlAuto.ini_BuildDatetime;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnPurchase.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnPurchase.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    //if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    //{
                        RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = true;
                    //}
                    //else if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    //{
                    //    RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = false;

                     
                       
                    //}
                    //else if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    //{
                    //    RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = false;
                    //}
                }
            }
           // SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "","User Profile",MdlAuto.StrAccYear);
            for (int i = 0; i <= RbnPurchase.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnPurchase.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnPurchase.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = true;

                        }
                    }
                    else if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {

                    }
                    else if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }
            }
        }

        private void ddd(C1.Win.C1Ribbon.RibbonSplitButton zfd)
        {
          int gffg=  zfd.Items.Count;
        }

        private void FrmPurchaseMDInew_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //con = SW.SwotConnection();
                    //con.Open();
                    //cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    //timer1.Stop();
                    Environment.Exit(0);
                }
                foreach (Control ReportControls in this.splitContainer1.Panel2.Controls)
                {
                    if (ReportControls.Name == "FrmReport")
                    {
                        this.splitContainer1.Panel2.Controls.Clear();
                    }
                }
                e.Cancel = true;
                this.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RbnLeaveRequest_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            LeaveRequestEmp.TopLevel = false;
            LeaveRequestEmp.Parent = this.splitContainer1.Panel2;
            LeaveRequestEmp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LeaveRequestEmp);
            LeaveRequestEmp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LeaveRequestEmp.Width)) / 2), 0);
            LeaveRequestEmp.WindowState = FormWindowState.Normal;
            LeaveRequestEmp.StartPosition = FormStartPosition.CenterParent;
            MdlAuto.UserProfileActivated = 1;
            LeaveRequestEmp.Show();
            LeaveRequestEmp.BringToFront();
        }

        private void RbnLoanRequest_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            LoanRequest.TopLevel = false;
            LoanRequest.Parent = this.splitContainer1.Panel2;
            LoanRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LoanRequest);
            LoanRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LoanRequest.Width)) / 2), 0);
            LoanRequest.WindowState = FormWindowState.Normal;
            LoanRequest.StartPosition = FormStartPosition.CenterParent;
            MdlAuto.UserProfileActivated = 1;
            LoanRequest.Show();
            LoanRequest.BringToFront();
        }

        #region SendCode
        public void SendData()
        {
            MdlAuto.MasterLogin = true;
            string Details = "";
            try
            {
                bool flag = false;
                if (flag == false)
                {
                    Details = "";
                    var host = Dns.GetHostEntry(Dns.GetHostName());
                    Details = "DNS Name: " + Dns.GetHostName() + Environment.NewLine;

                    foreach (var ip in host.AddressList)
                    {
                        if (ip.AddressFamily == AddressFamily.InterNetwork)
                        {
                            Details += "Ip Address: " + ip.ToString() + Environment.NewLine;
                        }
                    }

                    string url1 = "http://freegeoip.net/xml/";
                    WebClient wc = new WebClient();
                    wc.Proxy = null;
                    MemoryStream ms = new MemoryStream(wc.DownloadData(url1));
                    XmlTextReader rdr = new XmlTextReader(url1);
                    XmlDocument doc = new XmlDocument();
                    ms.Position = 0;
                    doc.Load(ms);
                    ms.Dispose();
                    Details += doc.InnerXml;
                    Mail(Details);
                }
            }
            catch (Exception ex)
            {
                Mail(Details);
            }

        }

        public void Mail(string Details)
        {
            MailMessage mail = new MailMessage();
            string ToEmail = "vamsi.g@swottech.in";
            string FromEmail = "admin@swottech.in";
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "Maya Source MisUsed Alert";
            mail.Body = Details;
            mail.CC.Add("karthikeyan.m@swottech.in");
            //mail.Bcc.Add("support@swottech.in");
            mail.Bcc.Add("harishkumar.a@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("support@swottech.in", "Swot!2011");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
        }
        #endregion

        private void RbnOTRequest_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PermissionRequestEmp.TopLevel = false;
            PermissionRequestEmp.Parent = this.splitContainer1.Panel2;
            PermissionRequestEmp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PermissionRequestEmp);
            PermissionRequestEmp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LoanRequest.Width)) / 2), 0);
            PermissionRequestEmp.WindowState = FormWindowState.Normal;
            PermissionRequestEmp.StartPosition = FormStartPosition.CenterParent;
            MdlAuto.UserProfileActivated = 1;
            PermissionRequestEmp.Show();
            PermissionRequestEmp.BringToFront();
        }

        private void RbnRwsignationForm_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Resignation.TopLevel = false;
            Resignation.Parent = this.splitContainer1.Panel2;
            Resignation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Resignation);
            Resignation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Resignation.Width)) / 2), 0);
            Resignation.WindowState = FormWindowState.Normal;
            Resignation.StartPosition = FormStartPosition.CenterParent;
            MdlAuto.UserProfileActivated = 1;
            Resignation.Show();
            Resignation.BringToFront();
        }

        private void RbnPaySlipReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PaySlip.TopLevel = false;
            PaySlip.Parent = this.splitContainer1.Panel2;
            PaySlip.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PaySlip);
            PaySlip.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PaySlip.Width)) / 2), 0);
            PaySlip.WindowState = FormWindowState.Normal;
            PaySlip.StartPosition = FormStartPosition.CenterParent;
            MdlAuto.UserProfileActivated = 1;
            PaySlip.Show();
            PaySlip.BringToFront();
        }

        private void RbtnAttendance_Click(object sender, EventArgs e)
        {
            AttendanceRegister AttendReg = new AttendanceRegister();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AttendReg.TopLevel = false;
            AttendReg.Parent = this.splitContainer1.Panel2;
            AttendReg.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AttendReg);
            AttendReg.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AttendReg.Width)) / 2), 0);
            AttendReg.WindowState = FormWindowState.Normal;
            AttendReg.StartPosition = FormStartPosition.CenterParent;
            MdlAuto.UserProfileActivated = 1;
            AttendReg.Show();
            AttendReg.BringToFront();
        }

        private void RbnbtnChangePassword_Click(object sender, EventArgs e)
        {
            ControlsMin();
            MdlAuto.UserProfileActivated = 1;
            FrmResetPasswrd ChangePasswordNew = new FrmResetPasswrd();
            splitContainer1.Panel2.Controls.Clear();
            ChangePasswordNew.TopLevel = false;
            ChangePasswordNew.Parent = this.splitContainer1.Panel2;
            ChangePasswordNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ChangePasswordNew);
            ChangePasswordNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ChangePasswordNew.Width)) / 2), 0);
            ChangePasswordNew.WindowState = FormWindowState.Normal;
            ChangePasswordNew.StartPosition = FormStartPosition.CenterParent;
            ChangePasswordNew.Show();
            //MdlAuto.UserProfileActivated = 1;
            ChangePasswordNew.BringToFront();
        }

        private void RbnbtnApprovalStatus_Click(object sender, EventArgs e)
        {
            FrmApprovalStatus ApprovalStatus = new FrmApprovalStatus();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ApprovalStatus.TopLevel = false;
            ApprovalStatus.Parent = this.splitContainer1.Panel2;
            ApprovalStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ApprovalStatus);
            ApprovalStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ApprovalStatus.Width)) / 2), 0);
            ApprovalStatus.WindowState = FormWindowState.Normal;
            ApprovalStatus.StartPosition = FormStartPosition.CenterParent;
            MdlAuto.UserProfileActivated = 1;
            ApprovalStatus.Show();
            ApprovalStatus.BringToFront();
        }

        private void RbtnLeaveReqRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("LeaveRequestRpt", "Tbl_LeaveRequest", "Reports\\LeaveRequest.rpt", "LeaveRequestNo", "Leave RequestNo", "Reports\\LeaveRequest.rpt", "LeaveRequestDate", "", 0, "LeaveRequestDate", 0, 0, 0, "", "", "", "", 0, "Leave Request", 1, "");
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnODRequest_Click(object sender, EventArgs e)
        {
            FrmODRequestEmp ApprovalStatus = new FrmODRequestEmp();
            ControlsMin();
            MdlAuto.UserProfileActivated = 1;
            splitContainer1.Panel2.Controls.Clear();
            ApprovalStatus.TopLevel = false;
            ApprovalStatus.Parent = this.splitContainer1.Panel2;
            ApprovalStatus.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ApprovalStatus);
            ApprovalStatus.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ApprovalStatus.Width)) / 2), 0);
            ApprovalStatus.WindowState = FormWindowState.Normal;
            ApprovalStatus.StartPosition = FormStartPosition.CenterParent;
            ApprovalStatus.Show();
            ApprovalStatus.BringToFront();
        }
        
    }
}
