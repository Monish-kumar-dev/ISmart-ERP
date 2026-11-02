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
    public partial class FrmAdminMDInew : Form
    {
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        SWOTCommon SW = new SWOTCommon();
        //**//Transaction Screens//**//
        FrmReport Report = new FrmReport();
        FrmRecInsp ReceiveInsp = new FrmRecInsp();
        FrmOTAllocation OTAllocation = new FrmOTAllocation();
        FrmOTEstimation OTEstimation = new FrmOTEstimation();
        FrmAttendance AttendanceTemp = new FrmAttendance();
        FrmEmployeeType EmpType = new FrmEmployeeType();

        public FrmAdminMDInew()
        {
            InitializeComponent();
        }

        private void ControlsMin()
        {
            Report.Hide();
            ReceiveInsp.Hide();
            OTAllocation.Hide();
            OTEstimation.Hide();
            AttendanceTemp.Hide();
        }

        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
   int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet)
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
        }

        private void FrmAdminMDInew_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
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

        private void FrmAdminMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Admin -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnQuality.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN" && MdlAuto.StrUserName != "SUPPORT")
            {
                SetVisibleMenu();
            }
            if (MdlAuto.StrUserName != "SWOT" || MdlAuto.StrUserName != "SUPPORT")
            {
                RBTNModuleDetails.Visible = false;
                ribbonSeparator1.Visible = false;
                ribbonSeparator5.Visible = false;
                //ribbonSeparator1.Visible = true;
                RbtnEncryption.Visible = false;
                if (MdlAuto.StrUserName == "SUPPORT")
                {
                    ribbonTab1.Visible = false;
                    ribbonTab2.Visible = false;
                    ribbonTab3.Visible = true;
                    RbtnRollMasterReport.Visible = false;
                    ribbonSeparator11.Visible = false;
                    Rbtn_TableDetails.Visible = true;
                }
                else 
                {
                    RbtnEncryption.Visible = true;
                    Rbtn_TableDetails.Visible = false;
                    RBTNModuleDetails.Visible = true;
                }
            }
        }

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnQuality.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnQuality.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnQuality.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnQuality.Tabs[i].Groups[0].Items[j].Visible = false;

                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnQuality.Tabs[i].Groups[0].Items[j].Visible = true;
                    }
                }
            }
            SetVisibleTrue();

        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Admin", "");
            for (int i = 0; i <= RbnQuality.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnQuality.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnQuality.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnQuality.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Name == "RbtnSEmpDetails")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSEmpDetails, Dt);
                        }

                    }
                    else if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].Visible == true)
                        {
                            RbnQuality.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }
            }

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
                for (int i = 0; i <= RbnQuality.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnQuality.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnQuality.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) ;
                        {
                            try
                            {
                                string name = RbnQuality.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnQuality.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception ex)
                            {
                                //Do Nothing
                            }
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void RgrpOrderProcessMaster_DialogLauncherClick(object sender, EventArgs e)
        {

        }

        private void RbtnRoleMaster_Click(object sender, EventArgs e)
        {
            ControlsMin();
            UserRoleMaster Role = new UserRoleMaster();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void RBtnUserCreation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            UserRights Role = new UserRights();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void RBTNModuleDetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmMayaModules Role = new FrmMayaModules();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
            ControlsMin();
            Form1 Role = new Form1();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void Rbtninvoicesetting_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //InvoiceSettingScreen invoicesetting = new InvoiceSettingScreen();
            //splitContainer1.Panel2.Controls.Clear();
            //invoicesetting.TopLevel = false;
            //invoicesetting.Parent = this.splitContainer1.Panel2;
            //invoicesetting.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(invoicesetting);
            //invoicesetting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(invoicesetting.Width)) / 2), 0);
            //invoicesetting.WindowState = FormWindowState.Normal;
            //invoicesetting.StartPosition = FormStartPosition.CenterParent;
            //invoicesetting.Show();
            //invoicesetting.BringToFront();
        }

        private void RbnbtnSettingScreen_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmSettingScreen Role = new FrmSettingScreen();
            //splitContainer1.Panel2.Controls.Clear();
            //Role.TopLevel = false;
            //Role.Parent = this.splitContainer1.Panel2;
            //Role.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Role);
            //Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            //Role.WindowState = FormWindowState.Normal;
            //Role.StartPosition = FormStartPosition.CenterParent;
            //Role.Show();
            //Role.BringToFront();    
            ControlsMin();
            InvoiceSettingScreen invoicesetting = new InvoiceSettingScreen();
            splitContainer1.Panel2.Controls.Clear();
            invoicesetting.TopLevel = false;
            invoicesetting.Parent = this.splitContainer1.Panel2;
            invoicesetting.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(invoicesetting);
            invoicesetting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(invoicesetting.Width)) / 2), 0);
            invoicesetting.WindowState = FormWindowState.Normal;
            invoicesetting.StartPosition = FormStartPosition.CenterParent;
            invoicesetting.Show();
            invoicesetting.BringToFront();
        }

        private void RbtnRollMasterReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmRoll Role = new FrmRoll();
            splitContainer1.Panel2.Controls.Clear();
            Role.TopLevel = false;
            Role.Parent = this.splitContainer1.Panel2;
            Role.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Role);
            Role.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Role.Width)) / 2), 0);
            Role.WindowState = FormWindowState.Normal;
            Role.StartPosition = FormStartPosition.CenterParent;
            Role.Show();
            Role.BringToFront();
        }

        private void Rbn_ClientMaster_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmClientMaster ClientMaster = new FrmClientMaster();
            splitContainer1.Panel2.Controls.Clear();
            ClientMaster.TopLevel = false;
            ClientMaster.Parent = this.splitContainer1.Panel2;
            ClientMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ClientMaster);
            ClientMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ClientMaster.Width)) / 2), 0);
            ClientMaster.WindowState = FormWindowState.Normal;
            ClientMaster.StartPosition = FormStartPosition.CenterParent;
            ClientMaster.Show();
            ClientMaster.BringToFront();
        }

        private void resetpassword_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmResetPasswrd resetpassword = new FrmResetPasswrd();
            splitContainer1.Panel2.Controls.Clear();
            resetpassword.TopLevel = false;
            resetpassword.Parent = this.splitContainer1.Panel2;
            resetpassword.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(resetpassword);
            resetpassword.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(resetpassword.Width)) / 2), 0);
            resetpassword.WindowState = FormWindowState.Normal;
            resetpassword.StartPosition = FormStartPosition.CenterParent;
            resetpassword.Show();
            resetpassword.BringToFront();
        }

        private void RbtnMailProcess_Click(object sender, EventArgs e)
        {
              ControlsMin();
            FrmMailProcess MailProcess = new FrmMailProcess();
            splitContainer1.Panel2.Controls.Clear();
            MailProcess.TopLevel = false;
            MailProcess.Parent = this.splitContainer1.Panel2;
            MailProcess.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MailProcess);
            MailProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MailProcess.Width)) / 2), 0);
            MailProcess.WindowState = FormWindowState.Normal;
            MailProcess.StartPosition = FormStartPosition.CenterParent;
            MailProcess.Show();
            MailProcess.BringToFront();
        }

        private void RbtnApprovalSetup_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmApprodSetup AppSetup = new FrmApprodSetup();
            splitContainer1.Panel2.Controls.Clear();
            AppSetup.TopLevel = false;
            AppSetup.Parent = this.splitContainer1.Panel2;
            AppSetup.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AppSetup);
            AppSetup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AppSetup.Width)) / 2), 0);
            AppSetup.WindowState = FormWindowState.Normal;
            AppSetup.StartPosition = FormStartPosition.CenterParent;
            AppSetup.Show();
            AppSetup.BringToFront();
        }

        private void RbtnAppValueWise_Click(object sender, EventArgs e)
        {
            ControlsMin();            
            FrmAppValueWise AppSetup = new FrmAppValueWise();
            splitContainer1.Panel2.Controls.Clear();
            AppSetup.TopLevel = false;
            AppSetup.Parent = this.splitContainer1.Panel2;
            AppSetup.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AppSetup);
            AppSetup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AppSetup.Width)) / 2), 0);
            AppSetup.WindowState = FormWindowState.Normal;
            AppSetup.StartPosition = FormStartPosition.CenterParent;
            AppSetup.Show();
            AppSetup.BringToFront();
        }

        private void Rbtn_TableDetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmTableDetails TableDetails = new FrmTableDetails();
            splitContainer1.Panel2.Controls.Clear();
            TableDetails.TopLevel = false;
            TableDetails.Parent = this.splitContainer1.Panel2;
            TableDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TableDetails);
            TableDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TableDetails.Width)) / 2), 0);
            TableDetails.WindowState = FormWindowState.Normal;
            TableDetails.StartPosition = FormStartPosition.CenterParent;
            TableDetails.Show();
            TableDetails.BringToFront();
        }

        private void RbtnGrade_Click(object sender, EventArgs e)
        {
            FrmGradeMaster Grade = new FrmGradeMaster();
            splitContainer1.Panel2.Controls.Clear();
            Grade.TopLevel = false;
            Grade.Parent = this.splitContainer1.Panel2;
            Grade.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Grade);
            Grade.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Grade.Width)) / 2), 0);
            Grade.WindowState = FormWindowState.Normal;
            Grade.StartPosition = FormStartPosition.CenterParent;
            Grade.Show();
            Grade.BringToFront();
        }

        private void RbtnDivision_Click(object sender, EventArgs e)
        {
            FrmDivision DivisionMaster = new FrmDivision();
            splitContainer1.Panel2.Controls.Clear();
            DivisionMaster.TopLevel = false;
            DivisionMaster.Parent = this.splitContainer1.Panel2;
            DivisionMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DivisionMaster);
            DivisionMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DivisionMaster.Width)) / 2), 0);
            DivisionMaster.WindowState = FormWindowState.Normal;
            DivisionMaster.StartPosition = FormStartPosition.CenterParent;
            DivisionMaster.Show();
            DivisionMaster.BringToFront();
        }

        private void ribbonRbtnDepartmentButton1_Click(object sender, EventArgs e)
        {
            FrmDepartment Department = new FrmDepartment(); ;
            splitContainer1.Panel2.Controls.Clear();
            Department.TopLevel = false;
            Department.Parent = this.splitContainer1.Panel2;
            Department.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Department);
            Department.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Department.Width)) / 2), 0);
            Department.WindowState = FormWindowState.Normal;
            Department.StartPosition = FormStartPosition.CenterParent;
            Department.Show();
            Department.BringToFront();
        }

        private void RbtnDesignation_Click(object sender, EventArgs e)
        {
            FrmDesignation Designation = new FrmDesignation();
            splitContainer1.Panel2.Controls.Clear();
            Designation.TopLevel = false;
            Designation.Parent = this.splitContainer1.Panel2;
            Designation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Designation);
            Designation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Designation.Width)) / 2), 0);
            Designation.WindowState = FormWindowState.Normal;
            Designation.StartPosition = FormStartPosition.CenterParent;
            Designation.Show();
            Designation.BringToFront();
        }

        private void RbtnEmployeeType_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            EmpType.TopLevel = false;
            EmpType.Parent = this.splitContainer1.Panel2;
            EmpType.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmpType);
            EmpType.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmpType.Width)) / 2), 0);
            EmpType.WindowState = FormWindowState.Normal;
            EmpType.StartPosition = FormStartPosition.CenterParent;
            EmpType.Show();
            EmpType.BringToFront();
        }

        private void RbtnEmployeeCategoey_Click(object sender, EventArgs e)
        {
            FrmEmployeeCategory EmpCategory = new FrmEmployeeCategory();
            splitContainer1.Panel2.Controls.Clear();
            EmpCategory.TopLevel = false;
            EmpCategory.Parent = this.splitContainer1.Panel2;
            EmpCategory.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmpCategory);
            EmpCategory.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmpCategory.Width)) / 2), 0);
            EmpCategory.WindowState = FormWindowState.Normal;
            EmpCategory.StartPosition = FormStartPosition.CenterParent;
            EmpCategory.Show();
            EmpCategory.BringToFront();
        }

        private void RbtnEmployee_Click(object sender, EventArgs e)
        {
            FrmEmployee Employee = new FrmEmployee();
            splitContainer1.Panel2.Controls.Clear();
            Employee.TopLevel = false;
            Employee.Parent = this.splitContainer1.Panel2;
            Employee.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Employee);
            Employee.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Employee.Width)) / 2), 0);
            Employee.WindowState = FormWindowState.Normal;
            Employee.StartPosition = FormStartPosition.CenterParent;
            Employee.Show();
            Employee.BringToFront();
        }

        private void IAFTDocuments_Click(object sender, EventArgs e)
        {
            IAFTDocuments IAFT = new IAFTDocuments();
            splitContainer1.Panel2.Controls.Clear();
            IAFT.TopLevel = false;
            IAFT.Parent = this.splitContainer1.Panel2;
            IAFT.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IAFT);
            IAFT.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IAFT.Width)) / 2), 0);
            IAFT.WindowState = FormWindowState.Normal;
            IAFT.StartPosition = FormStartPosition.CenterParent;
            IAFT.Show();
            IAFT.BringToFront();
        }

        }      
    }

