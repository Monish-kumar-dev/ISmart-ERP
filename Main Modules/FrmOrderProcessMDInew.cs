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
    public partial class FrmOrderProcessMDInew : Form
    {

        Blayer BL = new Blayer();

        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();

        //ScheduleAmendmentApproval SchAmdApp = new ScheduleAmendmentApproval();
        //FrmScheduleSummary ScheduleSummaryReport = new FrmScheduleSummary();
        //FrmDistributor Distributor = new FrmDistributor();
        // FrmStickerConfig StickConfig = new FrmStickerConfig();
        // FrmProductDetails Product = new FrmProductDetails();       
        //WorkOrderAcceptance WorkOrderApp = new WorkOrderAcceptance();
        //WorkOrderAmendment_Approval WorkOrderAmdApp = new WorkOrderAmendment_Approval();
      
      

        FrmReport Report = new FrmReport();
        WorkOrderAmendMent WorkOrderAmd = new WorkOrderAmendMent();
        FrmRepNew RepNew = new FrmRepNew();
        frmMCSprint MscPrint = new frmMCSprint();
        FrmTentativeSch TenSch = new FrmTentativeSch();
    
       
       

       
        ReportView Rpt = new ReportView();
        FrmSchDesRpt SchDes = new FrmSchDesRpt();
       
     
        

        private int childFormNumber = 0;

        public FrmOrderProcessMDInew()
        {
            InitializeComponent();
        }

        private void ShowNewForm(object sender, EventArgs e)
        {
            Form childForm = new Form();
            childForm.MdiParent = this;
            childForm.Text = "Window " + childFormNumber++;
            childForm.Show();
        }

        private void OpenFile(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Personal);
            openFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*";
            if (openFileDialog.ShowDialog(this) == DialogResult.OK)
            {
                string FileName = openFileDialog.FileName;
            }
        }

        private void SaveAsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Personal);
            saveFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*";
            if (saveFileDialog.ShowDialog(this) == DialogResult.OK)
            {
                string FileName = saveFileDialog.FileName;
            }
        }

        private void ExitToolsStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();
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
                for (int i = 0; i <= RbnOrderProcess.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnOrderProcess.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                        {
                            try
                            {
                              

                                string name = RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnOrderProcess.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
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

        private void FrmOrderProcessMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Marketing -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnOrderProcess.Height-8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }
        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnOrderProcess.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnOrderProcess.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = false;
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbtnFGListing")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RsbtnFGListing);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnDespatch")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnDespatch);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummary")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnSummary);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoicesum")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnInvoicesum);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "Rbtngeneral")
                        //{
                        //    SW.SplitbuttonVisibleFalse(Rbtngeneral);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        //{
                        //    SW.SplitbuttonVisibleFalse(ribbonSplitButton1);
                        //}
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RBtnCustWorkOrder")
                        {
                            SW.SplitbuttonVisibleFalse(RBtnCustWorkOrder);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSchedule")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSchedule);
                        }
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbnGraphicalReport")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RsbnGraphicalReport);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbnSchedule")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RsbnSchedule);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbnTransactionReport")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RsbnTransactionReport);
                        //}

                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbnTransactionReport")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RsbnTransactionReport);
                        //}

                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RSplSalesOthers")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RSplSalesOthers);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnExportInvMenu1")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnExportInvMenu1);
                        //}
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnCust")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnCust);
                        }
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSplitInvoicePadma")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnSplitInvoicePadma);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnHundi")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnHundi);
                        //}
                         if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnMISReports")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnMISReports);
                        }
                         if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RntnmasterReport")
                         {
                             SW.SplitbuttonVisibleFalse(RntnmasterReport);
                         }
                         if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton2")
                         {
                             SW.SplitbuttonVisibleFalse(ribbonSplitButton2);
                         }
                         if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryReport")
                         {
                             SW.SplitbuttonVisibleFalse(RbtnSummaryReport);
                         }
                         //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnCustomizedReport")
                         //{
                         //    SW.SplitbuttonVisibleFalse(RbtnCustomizedReport);
                         //}
                        




                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Marketing", "");
            for (int i = 0; i <= RbnOrderProcess.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnOrderProcess.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnOrderProcess.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbtnFGListing")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RsbtnFGListing, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnDespatch")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnDespatch, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummary")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnSummary, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoicesum")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnInvoicesum, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "Rbtngeneral")
                        //{
                        //    SW.SplitbuttonVisibleTrue(Rbtngeneral,Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        //{
                        //    SW.SplitbuttonVisibleTrue(ribbonSplitButton1,Dt);
                        //}
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RBtnCustWorkOrder")
                        {
                            SW.SplitbuttonVisibleTrue(RBtnCustWorkOrder, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSchedule")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSchedule, Dt);
                        }
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbnGraphicalReport")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RsbnGraphicalReport, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbnSchedule")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RsbnSchedule, Dt);
                        //}
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoices")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnInvoices, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnExport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnExport, Dt);
                        }
                        
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RsbnTransactionReport")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RsbnTransactionReport, Dt);
                        //}

                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RSplSalesOthers")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RSplSalesOthers, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnExportInvMenu1")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnExportInvMenu1, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoicesum")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnInvoicesum, Dt);
                        //}
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummary")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSummary, Dt);
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnCust")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnCust, Dt);
                        }
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSplitInvoicePadma")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnSplitInvoicePadma, Dt);
                        //}
                        //if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnHundi")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnHundi, Dt);
                        //}
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnMISReports")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMISReports, Dt);
                        }
                        
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RntnmasterReport")
                        {
                            SW.SplitbuttonVisibleTrue(RntnmasterReport, Dt);
                           
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton2")
                        {
                            SW.SplitbuttonVisibleTrue(ribbonSplitButton2, Dt);
                           
                        }
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSummaryReport, Dt);

                        }
                        
                        
                        
                        // if (MdlAuto.CompanyName == "Sri Ganeshraam Enterprises")
                        //{
                        //    if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].Name == "RbtnInvoice")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnInvoice, Dt);
                        //}
                        
                        // }
                    }
                    else if (RbnOrderProcess.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnOrderProcess.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnOrderProcess.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }
            }
        }
        private void ControlsMin()
        {
            Report.Hide();
           
          
            MscPrint.Hide();
            WorkOrderAmd.Hide();
            
            TenSch.Hide();
          
            SchDes.Hide();
     
            
        }

        private void FrmOrderProcessMDI_Load(object sender, EventArgs e)
        {
            //splitContainer1.Panel1.Height = 143;
            //ribbon1.Height = 143;
            //this.splitContainer1.Panel1.AutoScroll = false;
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "ISMART -" + MdlAuto.StrAccYear;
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
            //MdlAuto.StrAccYear = AccountYear;
        }


        private void FrmOrderProcessMDInew_FormClosing(object sender, FormClosingEventArgs e)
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

        private void tbtnArea_Click(object sender, EventArgs e)
        {
            FrmAreaMaster Area = new FrmAreaMaster();
            splitContainer1.Panel2.Controls.Clear();
            Area.TopLevel = false;
            Area.Parent = this.splitContainer1.Panel2;
            Area.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Area);
            Area.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Area.Width)) / 2), 0);
            Area.WindowState = FormWindowState.Normal;
            Area.StartPosition = FormStartPosition.CenterParent;
            Area.Show();
            Area.BringToFront();
        }

        private void RbtnCustomer_Click(object sender, EventArgs e)
        {
            FrmCustomer Customer = new FrmCustomer();
            splitContainer1.Panel2.Controls.Clear();
            Customer.TopLevel = false;
            Customer.Parent = this.splitContainer1.Panel2;
            Customer.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Customer);
            Customer.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Customer.Width)) / 2), 0);
            Customer.WindowState = FormWindowState.Normal;
            Customer.StartPosition = FormStartPosition.CenterParent;
            Customer.Show();
            Customer.BringToFront();
        }

        private void RbtnUOM_Click(object sender, EventArgs e)
        {
            FrmUOM UOM = new FrmUOM();
            splitContainer1.Panel2.Controls.Clear();
            UOM.TopLevel = false;
            UOM.Parent = this.splitContainer1.Panel2;
            UOM.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(UOM);
            UOM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(UOM.Width)) / 2), 0);
            UOM.WindowState = FormWindowState.Normal;
            UOM.StartPosition = FormStartPosition.CenterParent;
            UOM.Show();
            UOM.BringToFront();
        }

        private void RbtnFieldForce_Click(object sender, EventArgs e)
        {
            FrmFieldForce Fieldforce = new FrmFieldForce();
            splitContainer1.Panel2.Controls.Clear();
            Fieldforce.TopLevel = false;
            Fieldforce.Parent = this.splitContainer1.Panel2;
            Fieldforce.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Fieldforce);
            Fieldforce.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Fieldforce.Width)) / 2), 0);
            Fieldforce.WindowState = FormWindowState.Normal;
            Fieldforce.StartPosition = FormStartPosition.CenterParent;
            Fieldforce.Show();
            Fieldforce.BringToFront();
        }

        private void RbtnMFGLocation_Click(object sender, EventArgs e)
        {
            FrmMFGLocation MFG = new FrmMFGLocation();
            splitContainer1.Panel2.Controls.Clear();
            MFG.TopLevel = false;
            MFG.Parent = this.splitContainer1.Panel2;
            MFG.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MFG);
            MFG.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MFG.Width)) / 2), 0);
            MFG.WindowState = FormWindowState.Normal;
            MFG.StartPosition = FormStartPosition.CenterParent;
            MFG.Show();
            MFG.BringToFront();
        }

        private void RbtnCurrency_Click(object sender, EventArgs e)
        {
            FrmCurrency Currency = new FrmCurrency();
            splitContainer1.Panel2.Controls.Clear();
            Currency.TopLevel = false;
            Currency.Parent = this.splitContainer1.Panel2;
            Currency.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Currency);
            Currency.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Currency.Width)) / 2), 0);
            Currency.WindowState = FormWindowState.Normal;
            Currency.StartPosition = FormStartPosition.CenterParent;
            Currency.Show();
            Currency.BringToFront();
        }

        private void RbtnJCCalendar_Click(object sender, EventArgs e)
        {
            FrmJcCalendar JCCalendar = new FrmJcCalendar();
            splitContainer1.Panel2.Controls.Clear();
            JCCalendar.TopLevel = false;
            JCCalendar.Parent = this.splitContainer1.Panel2;
            JCCalendar.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JCCalendar);
            JCCalendar.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JCCalendar.Width)) / 2), 0);
            JCCalendar.WindowState = FormWindowState.Normal;
            JCCalendar.StartPosition = FormStartPosition.CenterParent;
            JCCalendar.Show();
            JCCalendar.BringToFront();
        }

        private void RbtnPricePanel_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //PricePnl.TopLevel = false;
            //PricePnl.Parent = this.splitContainer1.Panel2;
            //PricePnl.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(PricePnl);
            //PricePnl.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PricePnl.Width)) / 2), 0);
            //PricePnl.WindowState = FormWindowState.Normal;
            //PricePnl.StartPosition = FormStartPosition.CenterParent;
            //PricePnl.Show();
            //PricePnl.BringToFront();
        }

        private void RbtnScheme_Click(object sender, EventArgs e)
        {
            FrmSchemeConsumer Scheme = new FrmSchemeConsumer();
            splitContainer1.Panel2.Controls.Clear();
            Scheme.TopLevel = false;
            Scheme.Parent = this.splitContainer1.Panel2;
            Scheme.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Scheme);
            Scheme.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Scheme.Width)) / 2), 0);
            Scheme.WindowState = FormWindowState.Normal;
            Scheme.StartPosition = FormStartPosition.CenterParent;
            Scheme.Show();
            Scheme.BringToFront();
        }

        private void RbtnDiscount_Click(object sender, EventArgs e)
        {
            FrmDiscountMaster DisMater = new FrmDiscountMaster();  
            splitContainer1.Panel2.Controls.Clear();
            DisMater.TopLevel = false;
            DisMater.Parent = this.splitContainer1.Panel2;
            DisMater.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DisMater);
            DisMater.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DisMater.Width)) / 2), 0);
            DisMater.WindowState = FormWindowState.Normal;
            DisMater.StartPosition = FormStartPosition.CenterParent;
            DisMater.Show();
            DisMater.BringToFront();
        }

        //private void RbtnFGListing_Click(object sender, EventArgs e)
        //{
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    ReportAssign("FGList", "Tbl_FGList", "Reports\\FGList.rpt", "LocationCode", "Location Code", "Reports\\FGList.rpt", "", "", 0, "", 0, 1, 0, "", "Item Code", "", "", 1, "FG List", 0, "");
        //    Report.MdiParent = this;
        //    Report.TopLevel = false;
        //    Report.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(Report);
        //    Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
        //    Report.WindowState = FormWindowState.Normal;
        //    Report.Show();
        //    Report.BringToFront();
        //    Report.FormActivated();
        //}

        private void RbtnInvoicePrint_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("InvoiceStk", "Tbl_InvoiceHd", "Reports//Invoicewh.rpt", "InvoiceNo", "Invoice No", "Reports//Invoicewh.rpt", "InvoiceDate", "Invoice Date", 0, "", 0, 1, 0, "CustomerCode", "Customer Code", "", "", 0, "Invoice", 1);
            ReportAssign("InvWareHouse", "Tbl_InvoiceHd", "Reports//Invoicewh.rpt", "LocationCode", "Location Code", "Reports//Invoicewh.rpt", "", "", 0, "InvoiceDate", 0, 1, 0, "InvoiceNo", "Invoice No", "", "", 0, "Invoice Ware House", 1, "AccYear");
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

        private void RbtnSalesRegister_Click(object sender, EventArgs e)
        {
            InvoiceReport InvReport = new InvoiceReport();
            splitContainer1.Panel2.Controls.Clear();
            InvReport.TopLevel = false;
            InvReport.Parent = this.splitContainer1.Panel2;
            InvReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvReport);
            InvReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvReport.Width)) / 2), 0);
            InvReport.WindowState = FormWindowState.Normal;
            InvReport.StartPosition = FormStartPosition.CenterParent;
            InvReport.Show();
            InvReport.BringToFront();
        }

        private void RbtnFGList_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("FGList", "Tbl_FGList", "Reports\\FGList.rpt", "LocationCode", "Location Code", "Reports\\FGList.rpt", "", "", 0, "", 0, 1, 0, "", "Item Code", "", "", 1, "FG List", 0, "");
            Report.MdiParent = this;
            Report.TopLevel = false;
            Report.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Report);
            Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            Report.WindowState = FormWindowState.Normal;
            Report.Show();
            Report.BringToFront();
            Report.FormActivated();
        }

        private void RbnFGScrReport_Click(object sender, EventArgs e)
        {
            FrmFGListRpt FGLIST = new FrmFGListRpt();
            splitContainer1.Panel2.Controls.Clear();
            FGLIST.TopLevel = false;
            FGLIST.Parent = this.splitContainer1.Panel2;
            FGLIST.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FGLIST);
            FGLIST.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FGLIST.Width)) / 2), 0);
            FGLIST.WindowState = FormWindowState.Normal;
            FGLIST.StartPosition = FormStartPosition.CenterParent;
            FGLIST.Show();
            FGLIST.BringToFront();
        }

        private void RBtnDespatchRep_Click(object sender, EventArgs e)
        {
            FrmDispatchReport Despatch = new FrmDispatchReport();
            splitContainer1.Panel2.Controls.Clear();
            Despatch.TopLevel = false;
            Despatch.Parent = this.splitContainer1.Panel2;
            Despatch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Despatch);
            Despatch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Despatch.Width)) / 2), 0);
            Despatch.WindowState = FormWindowState.Normal;
            Despatch.StartPosition = FormStartPosition.CenterParent;
            Despatch.Show();
            Despatch.BringToFront();
        }

        private void RBtnFactInvReport_Click(object sender, EventArgs e)
        {
        }

        private void RBtnStockCumulative_Click(object sender, EventArgs e)
        {
            FrmStockCumRpt StockCum = new FrmStockCumRpt();
            splitContainer1.Panel2.Controls.Clear();
            StockCum.TopLevel = false;
            StockCum.Parent = this.splitContainer1.Panel2;
            StockCum.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockCum);
            StockCum.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockCum.Width)) / 2), 0);
            StockCum.WindowState = FormWindowState.Normal;
            StockCum.StartPosition = FormStartPosition.CenterParent;
            StockCum.Show();
            StockCum.BringToFront();
        }

        private void RBNBtnCustomerBankDet_Click(object sender, EventArgs e)
        {

            FrmBankAccountSales Bank = new FrmBankAccountSales();  
            splitContainer1.Panel2.Controls.Clear();
            Bank.TopLevel = false;
            Bank.Parent = this.splitContainer1.Panel2;
            Bank.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Bank);
            Bank.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Bank.Width)) / 2), 0);
            Bank.WindowState = FormWindowState.Normal;
            Bank.StartPosition = FormStartPosition.CenterParent;
            Bank.Show();
            Bank.BringToFront();
        }

        private void rbnbtnPurchBillPend_Click(object sender, EventArgs e)
        {
            FrmPurchasBillPend PurchasBillPend = new FrmPurchasBillPend();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PurchasBillPend.TopLevel = false;
            PurchasBillPend.Parent = this.splitContainer1.Panel2;
            PurchasBillPend.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchasBillPend);
            PurchasBillPend.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchasBillPend.Width)) / 2), 0);
            PurchasBillPend.WindowState = FormWindowState.Normal;
            PurchasBillPend.StartPosition = FormStartPosition.CenterParent;
            PurchasBillPend.Show();
            PurchasBillPend.BringToFront();
        }

        private void RbtnTariffMaster_Click(object sender, EventArgs e)
        {
            FrmTariff Tariff = new FrmTariff();
       
            splitContainer1.Panel2.Controls.Clear();
            Tariff.TopLevel = false;
            Tariff.Parent = this.splitContainer1.Panel2;
            Tariff.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Tariff);
            Tariff.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Tariff.Width)) / 2), 0);
            Tariff.WindowState = FormWindowState.Normal;
            Tariff.StartPosition = FormStartPosition.CenterParent;
            Tariff.Show();
            Tariff.BringToFront();
        }

        private void rBtnArdStock_Click(object sender, EventArgs e)
        {

            frmConsolidatedARDStock ARDStock = new frmConsolidatedARDStock();
            splitContainer1.Panel2.Controls.Clear();
            ARDStock.TopLevel = false;
            ARDStock.Parent = this.splitContainer1.Panel2;
            ARDStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ARDStock);
            ARDStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ARDStock.Width)) / 2), 0);
            ARDStock.WindowState = FormWindowState.Normal;
            ARDStock.StartPosition = FormStartPosition.CenterParent;
            ARDStock.Show();
            ARDStock.BringToFront();

        }

        private void rBtnAnnualTarget_Click(object sender, EventArgs e)
        {
            //frmSalesAnnualTarget AnnualTarget = new frmSalesAnnualTarget();
            //splitContainer1.Panel2.Controls.Clear();
            //AnnualTarget.TopLevel = false;
            //AnnualTarget.Parent = this.splitContainer1.Panel2;
            //AnnualTarget.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(AnnualTarget);
            //AnnualTarget.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AnnualTarget.Width)) / 2), 0);
            //AnnualTarget.WindowState = FormWindowState.Normal;
            //AnnualTarget.StartPosition = FormStartPosition.CenterParent;
            //AnnualTarget.Show();
            //AnnualTarget.BringToFront();
        }

 

        private void RbtnTradeReport_Click(object sender, EventArgs e)
        {
            TradeReport TreadeRep = new TradeReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TreadeRep.TopLevel = false;
            TreadeRep.Parent = this.splitContainer1.Panel2;
            TreadeRep.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TreadeRep);
            TreadeRep.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TreadeRep.Width)) / 2), 0);
            TreadeRep.WindowState = FormWindowState.Normal;
            TreadeRep.StartPosition = FormStartPosition.CenterParent;
            TreadeRep.Show();
            TreadeRep.BringToFront();
        }



        private void RbnCSVsExpense_Click(object sender, EventArgs e)
        {

            FrmCostcenteVsExpenseMap CSExpense = new FrmCostcenteVsExpenseMap();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CSExpense.TopLevel = false;
            CSExpense.Parent = this.splitContainer1.Panel2;
            CSExpense.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CSExpense);
            CSExpense.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CSExpense.Width)) / 2), 0);
            CSExpense.WindowState = FormWindowState.Normal;
            CSExpense.StartPosition = FormStartPosition.CenterParent;
            CSExpense.Show();
            CSExpense.BringToFront();

        }

        private void RbtnBlockMaster_Click(object sender, EventArgs e)
        {
            FrmBlockMaster BlockMaster = new FrmBlockMaster();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BlockMaster.TopLevel = false;
            BlockMaster.Parent = this.splitContainer1.Panel2;
            BlockMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BlockMaster);
            BlockMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BlockMaster.Width)) / 2), 0);
            BlockMaster.WindowState = FormWindowState.Normal;
            BlockMaster.StartPosition = FormStartPosition.CenterParent;
            BlockMaster.Show();
            BlockMaster.BringToFront();
        }

        private void sprbnturnovervalue_Click(object sender, EventArgs e)
        {
            TurnOverReport BlockMaster = new TurnOverReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BlockMaster.TopLevel = false;
            BlockMaster.Parent = this.splitContainer1.Panel2;
            BlockMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BlockMaster);
            BlockMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BlockMaster.Width)) / 2), 0);
            BlockMaster.WindowState = FormWindowState.Normal;
            BlockMaster.StartPosition = FormStartPosition.CenterParent;
            BlockMaster.Show();
            BlockMaster.BringToFront();
        }

        private void sprbnturnoverqty_Click(object sender, EventArgs e)
        {
            FrmTurnOverRpt TOReport = new FrmTurnOverRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TOReport.TopLevel = false;
            TOReport.Parent = this.splitContainer1.Panel2;
            TOReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TOReport);
            TOReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TOReport.Width)) / 2), 0);
            TOReport.WindowState = FormWindowState.Normal;
            TOReport.StartPosition = FormStartPosition.CenterParent;
            TOReport.Show();
            TOReport.BringToFront();
        }

        private void spChainStore_Click(object sender, EventArgs e)
        {
            FrmChainStore chainstore = new FrmChainStore();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            chainstore.TopLevel = false;
            chainstore.Parent = this.splitContainer1.Panel2;
            chainstore.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(chainstore);
            chainstore.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(chainstore.Width)) / 2), 0);
            chainstore.WindowState = FormWindowState.Normal;
            chainstore.StartPosition = FormStartPosition.CenterParent;
            chainstore.Show();
            chainstore.BringToFront();
        }

        private void spSalesHierarchy_Click(object sender, EventArgs e)
        {
            SalesHierachy SalesHierachy = new SalesHierachy();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SalesHierachy.TopLevel = false;
            SalesHierachy.Parent = this.splitContainer1.Panel2;
            SalesHierachy.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesHierachy);
            SalesHierachy.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesHierachy.Width)) / 2), 0);
            SalesHierachy.WindowState = FormWindowState.Normal;
            SalesHierachy.StartPosition = FormStartPosition.CenterParent;
            SalesHierachy.Show();
            SalesHierachy.BringToFront();
        }

        private void spSalesStructure_Click(object sender, EventArgs e)
        {
            FrmSalesStructue salesstruct = new FrmSalesStructue();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            salesstruct.TopLevel = false;
            salesstruct.Parent = this.splitContainer1.Panel2;
            salesstruct.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(salesstruct);
            salesstruct.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(salesstruct.Width)) / 2), 0);
            salesstruct.WindowState = FormWindowState.Normal;
            salesstruct.StartPosition = FormStartPosition.CenterParent;
            salesstruct.Show();
            salesstruct.BringToFront();
        }

        private void spIncentiveDetails_Click(object sender, EventArgs e)
        {
            IncentiveMaster IncenMaster = new IncentiveMaster();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            IncenMaster.TopLevel = false;
            IncenMaster.Parent = this.splitContainer1.Panel2;
            IncenMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IncenMaster);
            IncenMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IncenMaster.Width)) / 2), 0);
            IncenMaster.WindowState = FormWindowState.Normal;
            IncenMaster.StartPosition = FormStartPosition.CenterParent;
            IncenMaster.Show();
            IncenMaster.BringToFront();

        }

        private void RBtnChainStoreAnalysis_Click(object sender, EventArgs e)
        {
            FrmChainStroeAnalysisReport CSAnalysis = new FrmChainStroeAnalysisReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CSAnalysis.TopLevel = false;
            CSAnalysis.Parent = this.splitContainer1.Panel2;
            CSAnalysis.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CSAnalysis);
            CSAnalysis.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CSAnalysis.Width)) / 2), 0);
            CSAnalysis.WindowState = FormWindowState.Normal;
            CSAnalysis.StartPosition = FormStartPosition.CenterParent;
            CSAnalysis.Show();
            CSAnalysis.BringToFront();
        }

        private void RBtnChequeUsage_Click(object sender, EventArgs e)
        {
            FrmChequeUsageReport chequeUsage = new FrmChequeUsageReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            chequeUsage.TopLevel = false;
            chequeUsage.Parent = this.splitContainer1.Panel2;
            chequeUsage.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(chequeUsage);
            chequeUsage.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(chequeUsage.Width)) / 2), 0);
            chequeUsage.WindowState = FormWindowState.Normal;
            chequeUsage.StartPosition = FormStartPosition.CenterParent;
            chequeUsage.Show();
            chequeUsage.BringToFront();
        }

        private void SplDisStructure_Click(object sender, EventArgs e)
        {
            FrmDiscountStructure dicstructure = new FrmDiscountStructure();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            dicstructure.TopLevel = false;
            dicstructure.Parent = this.splitContainer1.Panel2;
            dicstructure.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(dicstructure);
            dicstructure.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(dicstructure.Width)) / 2), 0);
            dicstructure.WindowState = FormWindowState.Normal;
            dicstructure.StartPosition = FormStartPosition.CenterParent;
            dicstructure.Show();
            dicstructure.BringToFront();

        }

        private void RBtnTargerVsActual_Click(object sender, EventArgs e)
        {

            FrmTargetVsActual TargetVsActual = new FrmTargetVsActual();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TargetVsActual.TopLevel = false;
            TargetVsActual.Parent = this.splitContainer1.Panel2;
            TargetVsActual.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TargetVsActual);
            TargetVsActual.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TargetVsActual.Width)) / 2), 0);
            TargetVsActual.WindowState = FormWindowState.Normal;
            TargetVsActual.StartPosition = FormStartPosition.CenterParent;
            TargetVsActual.Show();
            TargetVsActual.BringToFront();
        }

        private void SplRedReport_Click(object sender, EventArgs e)
        {
            FrmRedReport RedReport = new FrmRedReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RedReport.TopLevel = false;
            RedReport.Parent = this.splitContainer1.Panel2;
            RedReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RedReport);
            RedReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RedReport.Width)) / 2), 0);
            RedReport.WindowState = FormWindowState.Normal;
            RedReport.StartPosition = FormStartPosition.CenterParent;
            RedReport.Show();
            RedReport.BringToFront();
        }

        private void RBtnSalesReports_Click(object sender, EventArgs e)
        {
            FrmSaleDetailsAll SalesDetails = new FrmSaleDetailsAll();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SalesDetails.TopLevel = false;
            SalesDetails.Parent = this.splitContainer1.Panel2;
            SalesDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesDetails);
            SalesDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesDetails.Width)) / 2), 0);
            SalesDetails.WindowState = FormWindowState.Normal;
            SalesDetails.StartPosition = FormStartPosition.CenterParent;
            SalesDetails.Show();
            SalesDetails.BringToFront();
        }

        private void RbtnSalesreturnRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SalesRet", "tbl_salesreturnHd", "Reports\\salesreturnwarRpt.rpt", "LocationCode", "Location Code", "Reports\\salesreturnwarRpt.rpt", "", "", 0, "SalesReturnDate", 0, 1, 0, "SalesReturnNo", "SalesReturn No", "", "", 0, "Sales Return", 1, "AccYear");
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

        private void RbnIncentiveReport_Click(object sender, EventArgs e)
        {

            FrmIncentiveReport IncentiveReport = new FrmIncentiveReport();
            splitContainer1.Panel2.Controls.Clear();
            IncentiveReport.TopLevel = false;
            IncentiveReport.Parent = this.splitContainer1.Panel2;
            IncentiveReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IncentiveReport);
            IncentiveReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IncentiveReport.Width)) / 2), 0);
            IncentiveReport.WindowState = FormWindowState.Normal;
            IncentiveReport.StartPosition = FormStartPosition.CenterParent;
            IncentiveReport.Show();
            IncentiveReport.BringToFront();
        }

        private void RbtnCustEnquiry_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnFeasibilityStudy_Click(object sender, EventArgs e)
        {
            FeasibilityStudy FeasStudy = new FeasibilityStudy();
            splitContainer1.Panel2.Controls.Clear();
            FeasStudy.TopLevel = false;
            FeasStudy.Parent = this.splitContainer1.Panel2;
            FeasStudy.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FeasStudy);
            FeasStudy.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FeasStudy.Width)) / 2), 0);
            FeasStudy.WindowState = FormWindowState.Normal;
            FeasStudy.StartPosition = FormStartPosition.CenterParent;
            FeasStudy.Show();
            FeasStudy.BringToFront();
        }

        private void RbtnCostEst_Click(object sender, EventArgs e)
        {
            FrmCostEstimation CostEst = new FrmCostEstimation();
            splitContainer1.Panel2.Controls.Clear();
            CostEst.TopLevel = false;
            CostEst.Parent = this.splitContainer1.Panel2;
            CostEst.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostEst);
            CostEst.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostEst.Width)) / 2), 0);
            CostEst.WindowState = FormWindowState.Normal;
            CostEst.StartPosition = FormStartPosition.CenterParent;
            CostEst.Show();
            CostEst.BringToFront();
        }

        private void RBtnCustQuot_Click(object sender, EventArgs e)
        {
           
        }

        private void rtbnCustWoAmd_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            WorkOrderAmd.TopLevel = false;
            WorkOrderAmd.Parent = this.splitContainer1.Panel2;
            WorkOrderAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkOrderAmd);
            WorkOrderAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkOrderAmd.Width)) / 2), 0);
            WorkOrderAmd.WindowState = FormWindowState.Normal;
            WorkOrderAmd.StartPosition = FormStartPosition.CenterParent;
            WorkOrderAmd.Show();
            WorkOrderAmd.BringToFront();
        }

        private void RbtnCustWoAmdApp_Click(object sender, EventArgs e)
        {
            WorkOrderAmendment_Approval WorkOrderAmdApp = new WorkOrderAmendment_Approval();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            WorkOrderAmdApp.TopLevel = false;
            WorkOrderAmdApp.Parent = this.splitContainer1.Panel2;
            WorkOrderAmdApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkOrderAmdApp);
            WorkOrderAmdApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkOrderAmdApp.Width)) / 2), 0);
            WorkOrderAmdApp.WindowState = FormWindowState.Normal;
            WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
            WorkOrderAmdApp.Show();
            WorkOrderAmdApp.BringToFront();
        }

        private void rbtnCustWoAcc_Click(object sender, EventArgs e)
        {
            WorkOrderAccept WorkOrderAcc = new WorkOrderAccept();
            splitContainer1.Panel2.Controls.Clear();
            WorkOrderAcc.TopLevel = false;
            WorkOrderAcc.Parent = this.splitContainer1.Panel2;
            WorkOrderAcc.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkOrderAcc);
            WorkOrderAcc.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkOrderAcc.Width)) / 2), 0);
            WorkOrderAcc.WindowState = FormWindowState.Normal;
            WorkOrderAcc.StartPosition = FormStartPosition.CenterParent;
            WorkOrderAcc.Show();
            WorkOrderAcc.BringToFront();
        }

        private void rbtnCustSchApp_Click(object sender, EventArgs e)
        {
            ScheduleApproval CustSchApp = new ScheduleApproval();
            splitContainer1.Panel2.Controls.Clear();
            CustSchApp.TopLevel = false;
            CustSchApp.Parent = this.splitContainer1.Panel2;
            CustSchApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustSchApp);
            CustSchApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustSchApp.Width)) / 2), 0);
            CustSchApp.WindowState = FormWindowState.Normal;
            CustSchApp.StartPosition = FormStartPosition.CenterParent;
            CustSchApp.Show();
            CustSchApp.BringToFront();
        }

        private void rbtnTenSch_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TenSch.TopLevel = false;
            TenSch.Parent = this.splitContainer1.Panel2;
            TenSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TenSch);
            TenSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TenSch.Width)) / 2), 0);
            TenSch.WindowState = FormWindowState.Normal;
            TenSch.StartPosition = FormStartPosition.CenterParent;
            TenSch.Show();
            TenSch.BringToFront();
        }

        private void rbtnCustSchAmdApp_Click(object sender, EventArgs e)
        {
            ScheduleAmendmentApproval SchAmdApp = new ScheduleAmendmentApproval();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SchAmdApp.TopLevel = false;
            SchAmdApp.Parent = this.splitContainer1.Panel2;
            SchAmdApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SchAmdApp);
            SchAmdApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SchAmdApp.Width)) / 2), 0);
            SchAmdApp.WindowState = FormWindowState.Normal;
            SchAmdApp.StartPosition = FormStartPosition.CenterParent;
            SchAmdApp.Show();
            SchAmdApp.BringToFront();
        }

        private void rbtnConRev_Click(object sender, EventArgs e)
        {
            ContractReviewForPurchaseOrder ConRev = new ContractReviewForPurchaseOrder();
            splitContainer1.Panel2.Controls.Clear();
            ConRev.TopLevel = false;
            ConRev.Parent = this.splitContainer1.Panel2;
            ConRev.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ConRev);
            ConRev.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ConRev.Width)) / 2), 0);
            ConRev.WindowState = FormWindowState.Normal;
            ConRev.StartPosition = FormStartPosition.CenterParent;
            ConRev.Show();
            ConRev.BringToFront();
        }

        private void rbtnDespatchPlan_Click(object sender, EventArgs e)
        {
           
        }

        private void rbtnDC_Click(object sender, EventArgs e)
        {
            FrmDC DC = new FrmDC();
            splitContainer1.Panel2.Controls.Clear();
            DC.TopLevel = false;
            DC.Parent = this.splitContainer1.Panel2;
            DC.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DC);
            DC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DC.Width)) / 2), 0);
            DC.WindowState = FormWindowState.Normal;
            DC.StartPosition = FormStartPosition.CenterParent;
            DC.Show();
            DC.BringToFront();
        }

        private void rbtnInvoice_Click(object sender, EventArgs e)
        {
            frmInvoice Invoice = new frmInvoice();
            splitContainer1.Panel2.Controls.Clear();
            Invoice.TopLevel = false;
            Invoice.Parent = this.splitContainer1.Panel2;
            Invoice.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Invoice);
            Invoice.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Invoice.Width)) / 2), 0);
            Invoice.WindowState = FormWindowState.Normal;
            Invoice.StartPosition = FormStartPosition.CenterParent;
            Invoice.Show();
            Invoice.BringToFront();
        }

        private void rbtnWorkOrder_Click(object sender, EventArgs e)
        {
            WorkOrder WorkOrder = new WorkOrder();
            splitContainer1.Panel2.Controls.Clear();
            WorkOrder.TopLevel = false;
            WorkOrder.Parent = this.splitContainer1.Panel2;
            WorkOrder.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkOrder);
            WorkOrder.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkOrder.Width)) / 2), 0);
            WorkOrder.WindowState = FormWindowState.Normal;
            WorkOrder.StartPosition = FormStartPosition.CenterParent;
            WorkOrder.Show();
            WorkOrder.BringToFront();
        }

        private void RbnBtnCustItemMap_Click(object sender, EventArgs e)
        {
            FrmCustItemMap CustItem = new FrmCustItemMap();
            splitContainer1.Panel2.Controls.Clear();
            CustItem.TopLevel = false;
            CustItem.Parent = this.splitContainer1.Panel2;
            CustItem.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustItem);
            CustItem.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustItem.Width)) / 2), 0);
            CustItem.WindowState = FormWindowState.Normal;
            CustItem.StartPosition = FormStartPosition.CenterParent;
            CustItem.Show();
            CustItem.BringToFront();
        }

        private void rbtnWorkOrderAmd_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            WorkOrderAmd.TopLevel = false;
            WorkOrderAmd.Parent = this.splitContainer1.Panel2;
            WorkOrderAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkOrderAmd);
            WorkOrderAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkOrderAmd.Width)) / 2), 0);
            WorkOrderAmd.WindowState = FormWindowState.Normal;
            WorkOrderAmd.StartPosition = FormStartPosition.CenterParent;
            WorkOrderAmd.Show();
            WorkOrderAmd.BringToFront();
        }

        private void rbtnCustSch_Click(object sender, EventArgs e)
        {
            MonthlySchedule CustSch = new MonthlySchedule();
            splitContainer1.Panel2.Controls.Clear();
            CustSch.TopLevel = false;
            CustSch.Parent = this.splitContainer1.Panel2;
            CustSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustSch);
            CustSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustSch.Width)) / 2), 0);
            CustSch.WindowState = FormWindowState.Normal;
            CustSch.StartPosition = FormStartPosition.CenterParent;
            CustSch.Show();
            CustSch.BringToFront();
        }

        private void rbtnCustSchAmd_Click(object sender, EventArgs e)
        {
            ScheduleAmendment SchAmd = new ScheduleAmendment();
            splitContainer1.Panel2.Controls.Clear();
            SchAmd.TopLevel = false;
            SchAmd.Parent = this.splitContainer1.Panel2;
            SchAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SchAmd);
            SchAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SchAmd.Width)) / 2), 0);
            SchAmd.WindowState = FormWindowState.Normal;
            SchAmd.StartPosition = FormStartPosition.CenterParent;
            SchAmd.Show();
            SchAmd.BringToFront();
        }

        private void rbtnSchApproval_Click(object sender, EventArgs e)
        {
            ScheduleAmendmentApproval SchAmdApp = new ScheduleAmendmentApproval();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SchAmdApp.TopLevel = false;
            SchAmdApp.Parent = this.splitContainer1.Panel2;
            SchAmdApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SchAmdApp);
            SchAmdApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SchAmdApp.Width)) / 2), 0);
            SchAmdApp.WindowState = FormWindowState.Normal;
            SchAmdApp.StartPosition = FormStartPosition.CenterParent;
            SchAmdApp.Show();
            SchAmdApp.BringToFront();
        }

        private void rbtnTenSchedule_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TenSch.TopLevel = false;
            TenSch.Parent = this.splitContainer1.Panel2;
            TenSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TenSch);
            TenSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TenSch.Width)) / 2), 0);
            TenSch.WindowState = FormWindowState.Normal;
            TenSch.StartPosition = FormStartPosition.CenterParent;
            TenSch.Show();
            TenSch.BringToFront();
        }

        private void rbtnApproval_Click(object sender, EventArgs e)
        {
            WorkOrderAmendment_Approval WorkOrderAmdApp = new WorkOrderAmendment_Approval();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            WorkOrderAmdApp.TopLevel = false;
            WorkOrderAmdApp.Parent = this.splitContainer1.Panel2;
            WorkOrderAmdApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkOrderAmdApp);
            WorkOrderAmdApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkOrderAmdApp.Width)) / 2), 0);
            WorkOrderAmdApp.WindowState = FormWindowState.Normal;
            WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
            WorkOrderAmdApp.Show();
            WorkOrderAmdApp.BringToFront();
        }

        private void RbtnWOInvPnd_Click(object sender, EventArgs e)
        {
            //FrmWOInvPndRpt WOInvPnd = new FrmWOInvPndRpt();
            //splitContainer1.Panel2.Controls.Clear();
            //WOInvPnd.TopLevel = false;
            //WOInvPnd.Parent = this.splitContainer1.Panel2;
            //WOInvPnd.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(WOInvPnd);
            //WOInvPnd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WOInvPnd.Width)) / 2), 0);
            //WOInvPnd.WindowState = FormWindowState.Normal;
            //WOInvPnd.StartPosition = FormStartPosition.CenterParent;
            //WOInvPnd.Show();
            //WOInvPnd.BringToFront();
        }

        private void RbnReportBtn_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Rpt.TopLevel = false;
            Rpt.Parent = this.splitContainer1.Panel2;
            Rpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Rpt);
            Rpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Rpt.Width)) / 2), 0);
            Rpt.WindowState = FormWindowState.Normal;
            Rpt.StartPosition = FormStartPosition.CenterParent;
            Rpt.Show();
            Rpt.BringToFront();  
        }

        private void RbtnSchDes_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //SchDes.TopLevel = false;
            //SchDes.Parent = this.splitContainer1.Panel2;
            //SchDes.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(SchDes);
            //SchDes.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SchDes.Width)) / 2), 0);
            //SchDes.WindowState = FormWindowState.Normal;
            //SchDes.StartPosition = FormStartPosition.CenterParent;
            //SchDes.Show();
            //SchDes.BringToFront();
        }

        private void RbnBtnEnqQuotPnd_Click(object sender, EventArgs e)
        {
            //EnquiryQuotPending Enqpnd = new EnquiryQuotPending();
            //splitContainer1.Panel2.Controls.Clear();
            //Enqpnd.TopLevel = false;
            //Enqpnd.Parent = this.splitContainer1.Panel2;
            //Enqpnd.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Enqpnd);
            //Enqpnd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Enqpnd.Width)) / 2), 0);
            //Enqpnd.WindowState = FormWindowState.Normal;
            //Enqpnd.StartPosition = FormStartPosition.CenterParent;
            //Enqpnd.Show();
            //Enqpnd.BringToFront(); 
        }

        private void RbtnCostCategory_Click(object sender, EventArgs e)
        {
            FrmCostCategory CostCategory = new FrmCostCategory();
            splitContainer1.Panel2.Controls.Clear();
            CostCategory.TopLevel = false;
            CostCategory.Parent = this.splitContainer1.Panel2;
            CostCategory.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostCategory);
            CostCategory.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostCategory.Width)) / 2), 0);
            CostCategory.WindowState = FormWindowState.Normal;
            CostCategory.StartPosition = FormStartPosition.CenterParent;
            CostCategory.Show();
            CostCategory.BringToFront();
        }

        private void RbtnLocation_Click(object sender, EventArgs e)
        {

            FrmLocation LocationMaster = new FrmLocation();
            splitContainer1.Panel2.Controls.Clear();
            LocationMaster.TopLevel = false;
            LocationMaster.Parent = this.splitContainer1.Panel2;
            LocationMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LocationMaster);
            LocationMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LocationMaster.Width)) / 2), 0);
            LocationMaster.WindowState = FormWindowState.Normal;
            LocationMaster.StartPosition = FormStartPosition.CenterParent;
            LocationMaster.Show();
            LocationMaster.BringToFront();
        }

        private void RbtnState_Click(object sender, EventArgs e)
        {
            FrmState State = new FrmState();
            splitContainer1.Panel2.Controls.Clear();
            State.TopLevel = false;
            State.Parent = this.splitContainer1.Panel2;
            State.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(State);
            State.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(State.Width)) / 2), 0);
            State.WindowState = FormWindowState.Normal;
            State.StartPosition = FormStartPosition.CenterParent;
            State.Show();
            State.BringToFront();
        }

        private void RbtnInvoiceRptNew_Click(object sender, EventArgs e)
        {
            //InvoiceReportNew InvoiceReportNew = new InvoiceReportNew();
            //splitContainer1.Panel2.Controls.Clear();
            //InvoiceReportNew.TopLevel = false;
            //InvoiceReportNew.Parent = this.splitContainer1.Panel2;
            //InvoiceReportNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(InvoiceReportNew);
            //InvoiceReportNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceReportNew.Width)) / 2), 0);
            //InvoiceReportNew.WindowState = FormWindowState.Normal;
            //InvoiceReportNew.StartPosition = FormStartPosition.CenterParent;
            //InvoiceReportNew.Show();
            //InvoiceReportNew.BringToFront();
        }
            
        private void RbtnWorkOrderRpt_Click(object sender, EventArgs e)
        {
            WorkOrderRpt OrderRpt = new WorkOrderRpt();
            splitContainer1.Panel2.Controls.Clear();
            OrderRpt.TopLevel = false;
            OrderRpt.Parent = this.splitContainer1.Panel2;
            OrderRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderRpt);
            OrderRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderRpt.Width)) / 2), 0);
            OrderRpt.WindowState = FormWindowState.Normal;
            OrderRpt.StartPosition = FormStartPosition.CenterParent;
            OrderRpt.Show();
            OrderRpt.BringToFront();
        }

      

        private void RbnGraphicSchedule_Click(object sender, EventArgs e)
        {
            //FrmGraphicalreport SalesReturn = new FrmGraphicalreport();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //SalesReturn.TopLevel = false;
            //SalesReturn.Parent = this.splitContainer1.Panel2;
            //SalesReturn.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(SalesReturn);
            //SalesReturn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesReturn.Width)) / 2), 0);
            //SalesReturn.WindowState = FormWindowState.Normal;
            //SalesReturn.StartPosition = FormStartPosition.CenterParent;
            //SalesReturn.Show();
            //SalesReturn.BringToFront();
        }

        private void RbtnSaleClassi_Click(object sender, EventArgs e)
        {

           
        }

        private void RBtnDespatchVsInvoice_Click(object sender, EventArgs e)
        {

            FrmDespatchVsInvoice DespatchVsInvoice = new FrmDespatchVsInvoice();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            DespatchVsInvoice.TopLevel = false;
            DespatchVsInvoice.Parent = this.splitContainer1.Panel2;
            DespatchVsInvoice.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DespatchVsInvoice);
            DespatchVsInvoice.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DespatchVsInvoice.Width)) / 2), 0);
            DespatchVsInvoice.WindowState = FormWindowState.Normal;
            DespatchVsInvoice.StartPosition = FormStartPosition.CenterParent;
            DespatchVsInvoice.Show();
            DespatchVsInvoice.BringToFront();

        }

        private void RbtnCustomerSchedule_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnCustomerScheduleAmnd_Click(object sender, EventArgs e)
        {
        }

        private void RbtnCustomerWorkOrder_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnCustomerWorkOrderAmnd_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnCustomerGroupMaster_Click(object sender, EventArgs e)
        {
            FrmCustomerGroup CustomerGroup = new FrmCustomerGroup();
            splitContainer1.Panel2.Controls.Clear();
            CustomerGroup.TopLevel = false;
            CustomerGroup.Parent = this.splitContainer1.Panel2;
            CustomerGroup.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustomerGroup);
            CustomerGroup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerGroup.Width)) / 2), 0);
            CustomerGroup.WindowState = FormWindowState.Normal;
            CustomerGroup.StartPosition = FormStartPosition.CenterParent;
            CustomerGroup.Show();
            CustomerGroup.BringToFront();
        }

        private void RbtnExportInvoice_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnARE1_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnCT3Entry_Click(object sender, EventArgs e)
        {
            }

        private void RbtnCustVSMonthSales_Click(object sender, EventArgs e)
        {
            CustomerVsMonth CustomerVsMonth = new CustomerVsMonth();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CustomerVsMonth.TopLevel = false;
            CustomerVsMonth.Parent = this.splitContainer1.Panel2;
            CustomerVsMonth.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustomerVsMonth);
            CustomerVsMonth.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerVsMonth.Width)) / 2), 0);
            CustomerVsMonth.WindowState = FormWindowState.Normal;
            CustomerVsMonth.StartPosition = FormStartPosition.CenterParent;
            CustomerVsMonth.Show();
            CustomerVsMonth.BringToFront();
        }

        private void RbtnMonthVsCust_Click(object sender, EventArgs e)
        {
            CustomerVsMonth CustomerVsMonth = new CustomerVsMonth();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CustomerVsMonth.TopLevel = false;
            CustomerVsMonth.Parent = this.splitContainer1.Panel2;
            CustomerVsMonth.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustomerVsMonth);
            CustomerVsMonth.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerVsMonth.Width)) / 2), 0);
            CustomerVsMonth.WindowState = FormWindowState.Normal;
            CustomerVsMonth.StartPosition = FormStartPosition.CenterParent;
            CustomerVsMonth.Show();
            CustomerVsMonth.BringToFront();
        }

        private void RBtnAmotizationSummary_Click(object sender, EventArgs e)
        {
            FrmAmortisationSummaryRpt AmortisationSummRpt = new FrmAmortisationSummaryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AmortisationSummRpt.TopLevel = false;
            AmortisationSummRpt.Parent = this.splitContainer1.Panel2;
            AmortisationSummRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AmortisationSummRpt);
            AmortisationSummRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AmortisationSummRpt.Width)) / 2), 0);
            AmortisationSummRpt.WindowState = FormWindowState.Normal;
            AmortisationSummRpt.StartPosition = FormStartPosition.CenterParent;
            AmortisationSummRpt.Show();
            AmortisationSummRpt.BringToFront();
        }

        private void RbtnBusinessVertical_Click(object sender, EventArgs e)
        {
            FrmBusinessVertical BusinessVertical = new FrmBusinessVertical();
            splitContainer1.Panel2.Controls.Clear();
            BusinessVertical.TopLevel = false;
            BusinessVertical.Parent = this.splitContainer1.Panel2;
            BusinessVertical.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BusinessVertical);
            BusinessVertical.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BusinessVertical.Width)) / 2), 0);
            BusinessVertical.WindowState = FormWindowState.Normal;
            BusinessVertical.StartPosition = FormStartPosition.CenterParent;
            BusinessVertical.Show();
            BusinessVertical.BringToFront();
        }

        private void RbtnSalesMRP_Click(object sender, EventArgs e)
        {
            FrmSalesMRP SalesMRP = new FrmSalesMRP();
            splitContainer1.Panel2.Controls.Clear();
            SalesMRP.TopLevel = false;
            SalesMRP.Parent = this.splitContainer1.Panel2;
            SalesMRP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesMRP);
            SalesMRP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesMRP.Width)) / 2), 0);
            SalesMRP.WindowState = FormWindowState.Normal;
            SalesMRP.StartPosition = FormStartPosition.CenterParent;
            SalesMRP.Show();
            SalesMRP.BringToFront();

        }


        private void RbnPurchasereturn_Click_1(object sender, EventArgs e)
        {
            
        }

        private void RbtnSalesCustomerGrn_Click(object sender, EventArgs e)
        {
            FrmCustGrn CustGrn = new FrmCustGrn();
            splitContainer1.Panel2.Controls.Clear();
            CustGrn.TopLevel = false;
            CustGrn.Parent = this.splitContainer1.Panel2;
            CustGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustGrn);
            CustGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustGrn.Width)) / 2), 0);
            CustGrn.WindowState = FormWindowState.Normal;
            CustGrn.StartPosition = FormStartPosition.CenterParent;
            CustGrn.Show();
            CustGrn.BringToFront();
        }

        private void RBtnExpInvReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnPackingRpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnbtnTarifRpt_Click(object sender, EventArgs e)
        {
            //FrmTariffHeadReport TariffHeadReport = new FrmTariffHeadReport();
            //splitContainer1.Panel2.Controls.Clear();
            //TariffHeadReport.TopLevel = false;
            //TariffHeadReport.Parent = this.splitContainer1.Panel2;
            //TariffHeadReport.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(TariffHeadReport);
            //TariffHeadReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TariffHeadReport.Width)) / 2), 0);
            //TariffHeadReport.WindowState = FormWindowState.Normal;
            //TariffHeadReport.StartPosition = FormStartPosition.CenterParent;
            //TariffHeadReport.Show();
            //TariffHeadReport.BringToFront();
        }

        private void RbtnCustomerEnquiry_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnInvoiceJobCardTrack_Click(object sender, EventArgs e)
        {
            //FrmInvoiceJobcardtrackRpt InvJobTrack = new FrmInvoiceJobcardtrackRpt();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //InvJobTrack.TopLevel = false;
            //InvJobTrack.Parent = this.splitContainer1.Panel2;
            //InvJobTrack.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(InvJobTrack);
            //InvJobTrack.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvJobTrack.Width)) / 2), 0);
            //InvJobTrack.WindowState = FormWindowState.Normal;
            //InvJobTrack.Show();
            //InvJobTrack.BringToFront();
        }

     

        private void RbtnPartVsSalesRpt_Click(object sender, EventArgs e)
        {
        }

        private void ribBtnHundiGrn_Click(object sender, EventArgs e)
        {
            FrmHundiGrnEntry InvJobTrack = new FrmHundiGrnEntry();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvJobTrack.TopLevel = false;
            InvJobTrack.Parent = this.splitContainer1.Panel2;
            InvJobTrack.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvJobTrack);
            InvJobTrack.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvJobTrack.Width)) / 2), 0);
            InvJobTrack.WindowState = FormWindowState.Normal;
            InvJobTrack.Show();
            InvJobTrack.BringToFront();
        }

        private void RbBtnHundiGrnrpt_Click(object sender, EventArgs e)
        {
           
        }

        private void rbtnInvoiceGST_Click(object sender, EventArgs e)
        {
        }

        private void rbtnWorkOrderGST_Click(object sender, EventArgs e)
        {
            WorkOrderGST WG = new WorkOrderGST();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            WG.TopLevel = false;
            WG.Parent = this.splitContainer1.Panel2;
            WG.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WG);
            WG.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WG.Width)) / 2), 0);
            WG.WindowState = FormWindowState.Normal;
            WG.Show();
            WG.BringToFront();
        }

        private void rbtnWorkOrderAmdGST_Click(object sender, EventArgs e)
        {
            WorkOrderAmendMentGST WAG = new WorkOrderAmendMentGST();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            WAG.TopLevel = false;
            WAG.Parent = this.splitContainer1.Panel2;
            WAG.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WAG);
            WAG.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WAG.Width)) / 2), 0);
            WAG.WindowState = FormWindowState.Normal;
            WAG.Show();
            WAG.BringToFront();

        }

        private void RBtnExpInvReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ExportInvoice", "Tbl_ExportInvHd", "Reports\\ExportInvoice.rpt", "LocationCode", "Location Code", "Reports\\ExportInvoice.rpt", "", "", 0, "ExportInvoiceDt", 0, 1, 0, "ExportInvoiceNo", "ExPort Invoice No", "", "", 0, "ExportInvoice", 1, "AccYear");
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

        private void RbtnPackingRpt_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ExportPackingInvoice", "Tbl_ExportInvHd", "Reports\\PACKING SLIP.rpt", "LocationCode", "Location Code", "Reports\\PACKING SLIP.rpt", "", "", 0, "ExportInvoiceNo", 0, 1, 0, "ExportInvoiceNo", "ExPort Invoice No", "", "", 0, "ExportInvoice", 1, "AccYear");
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

        private void RbtnSalesMaster_Click(object sender, EventArgs e)
        {
            //FrmSalesSummaryReport SalesSummary = new FrmSalesSummaryReport();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //SalesSummary.TopLevel = false;
            //SalesSummary.Parent = this.splitContainer1.Panel2;
            //SalesSummary.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(SalesSummary);
            //SalesSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesSummary.Width)) / 2), 0);
            //SalesSummary.WindowState = FormWindowState.Normal;
            //SalesSummary.Show();
            //SalesSummary.BringToFront();
        }

        private void RbtnDCDedails_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("DC", "Tbl_DcHd", "Reports//DC.rpt", "LocCode", "Location Code", "Reports//DC.rpt", "", "", 0, "DCDt", 0, 1, 0, "DCNo", "Dc No", "", "", 0, "Delivery Challan", 1, "");
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();  
        }

        private void RbtnAre1REport_Click(object sender, EventArgs e)
        {
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("ARERPt", "Tbl_ARE1Hd", "Reports\\ARERPt.rpt", "SINo", "ARE No", "Reports\\ARERPt.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "ARE Rpt", 1, "AccYear");
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
        }

        private void RbtnDespatchPlanRbt_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("Despatch Plan", "Tbl_DespatchPlanHd", "Reports//Despatch Plan.rpt", "PlanNo", "Plan No", "Reports//Despatch Plan.rpt", "", "", 0, "PlanDate", 0, 1, 0, "CustomerCode", "Customer Code", "", "", 0, "Despatch Plan", 1, "");
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();  
        }

        private void RbtnGRNTopPart_Click(object sender, EventArgs e)
        {
            FrmGRNTopPart GRNTopPart = new FrmGRNTopPart();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GRNTopPart.TopLevel = false;
            GRNTopPart.Parent = this.splitContainer1.Panel2;
            GRNTopPart.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GRNTopPart);
            GRNTopPart.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GRNTopPart.Width)) / 2), 0);
            GRNTopPart.WindowState = FormWindowState.Normal;
            GRNTopPart.Show();
            GRNTopPart.BringToFront();
        }

        private void RbtnInvItemwiseRpt_Click(object sender, EventArgs e)
        {
            //FrmInvoiceItemGraph InvoiceItem = new FrmInvoiceItemGraph();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //InvoiceItem.TopLevel = false;
            //InvoiceItem.Parent = this.splitContainer1.Panel2;
            //InvoiceItem.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(InvoiceItem);
            //InvoiceItem.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItem.Width)) / 2), 0);
            //InvoiceItem.WindowState = FormWindowState.Normal;
            //InvoiceItem.Show();
            //InvoiceItem.BringToFront();
        }

        private void RbtnInvTopCust_Click(object sender, EventArgs e)
        {
            FrmInvoiceTopCustomer InvoiceTopCustomer = new FrmInvoiceTopCustomer();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceTopCustomer.TopLevel = false;
            InvoiceTopCustomer.Parent = this.splitContainer1.Panel2;
            InvoiceTopCustomer.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceTopCustomer);
            InvoiceTopCustomer.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceTopCustomer.Width)) / 2), 0);
            InvoiceTopCustomer.WindowState = FormWindowState.Normal;
            InvoiceTopCustomer.Show();
            InvoiceTopCustomer.BringToFront();
        }

        private void RbtnInvTopPart_Click(object sender, EventArgs e)
        {
            FrmInvoiceTopPart InvoiceTopPart = new FrmInvoiceTopPart();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceTopPart.TopLevel = false;
            InvoiceTopPart.Parent = this.splitContainer1.Panel2;
            InvoiceTopPart.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceTopPart);
            InvoiceTopPart.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceTopPart.Width)) / 2), 0);
            InvoiceTopPart.WindowState = FormWindowState.Normal;
            InvoiceTopPart.Show();
            InvoiceTopPart.BringToFront();
        }

        private void RbtnSalesSumRpt_Click(object sender, EventArgs e)
        {
            FrmSalesSummary SalesSummary = new FrmSalesSummary();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SalesSummary.TopLevel = false;
            SalesSummary.Parent = this.splitContainer1.Panel2;
            SalesSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesSummary);
            SalesSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesSummary.Width)) / 2), 0);
            SalesSummary.WindowState = FormWindowState.Normal;
            SalesSummary.Show();
            SalesSummary.BringToFront();
        }

        private void RbtnInvoiceItemGraph_Click(object sender, EventArgs e)
        {
            FrmInvoiceItemGraph InvoiceItemGraph = new FrmInvoiceItemGraph();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnHundiGrnPndRpt_Click(object sender, EventArgs e)
        {
          
        }

        private void RbtnHundiGrnPndRpt_Click_1(object sender, EventArgs e)
        {

          

        }

        private void Rbtnsalesreport_Click(object sender, EventArgs e)
        {
            //SalesInvoiceReport InvoiceItemGraph = new SalesInvoiceReport();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //InvoiceItemGraph.TopLevel = false;
            //InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            //InvoiceItemGraph.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            //InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            //InvoiceItemGraph.WindowState = FormWindowState.Normal;
            //InvoiceItemGraph.Show();
            //InvoiceItemGraph.BringToFront();
        }

        private void RbtnInvoiceAutoRpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnInvoiceAutoRpt_Click_1(object sender, EventArgs e)
        {
           
        }

        private void RbtnInvoiceBillSystem_Click(object sender, EventArgs e)
        {
            
        }

      

        private void RbtnCustEnquiry_Click_1(object sender, EventArgs e)
        {
            CustEnquiry CustEnquiry = new CustEnquiry();

            splitContainer1.Panel2.Controls.Clear();
            CustEnquiry.TopLevel = false;
            CustEnquiry.Parent = this.splitContainer1.Panel2;
            CustEnquiry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustEnquiry);
            CustEnquiry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustEnquiry.Width)) / 2), 0);
            CustEnquiry.WindowState = FormWindowState.Normal;
            CustEnquiry.StartPosition = FormStartPosition.CenterParent;
            CustEnquiry.Show();
            CustEnquiry.BringToFront();
        }

        private void RBtnCustQuot_Click_1(object sender, EventArgs e)
        {

        }

        private void rbtnInvoiceGST_Click_1(object sender, EventArgs e)
        {

            frmInvoiceGST InvoiceGSt = new frmInvoiceGST();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceGSt.TopLevel = false;
            InvoiceGSt.Parent = this.splitContainer1.Panel2;
            InvoiceGSt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceGSt);
            InvoiceGSt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceGSt.Width)) / 2), 0);
            InvoiceGSt.WindowState = FormWindowState.Normal;
            InvoiceGSt.StartPosition = FormStartPosition.CenterParent;
            InvoiceGSt.Show();
            InvoiceGSt.BringToFront();
        }

        private void RbtnExportInvoice_Click_1(object sender, EventArgs e)
        {
        }

        private void RBtnCustQuot_Click_2(object sender, EventArgs e)
        {

            FrmCustomerQuot CustQuot = new FrmCustomerQuot();
            splitContainer1.Panel2.Controls.Clear();
            CustQuot.TopLevel = false;
            CustQuot.Parent = this.splitContainer1.Panel2;
            CustQuot.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustQuot);
            CustQuot.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustQuot.Width)) / 2), 0);
            CustQuot.WindowState = FormWindowState.Normal;
            CustQuot.StartPosition = FormStartPosition.CenterParent;
            CustQuot.Show();
            CustQuot.BringToFront();
        }

        private void RbtnSaleClassi_Click_1(object sender, EventArgs e)
        {
            CustWoItem SaleClassi = new CustWoItem();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SaleClassi.TopLevel = false;
            SaleClassi.Parent = this.splitContainer1.Panel2;
            SaleClassi.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SaleClassi);
            SaleClassi.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SaleClassi.Width)) / 2), 0);
            SaleClassi.WindowState = FormWindowState.Normal;
            SaleClassi.StartPosition = FormStartPosition.CenterParent;
            SaleClassi.Show();
            SaleClassi.BringToFront();

        }

        private void RbnSalesreturn_Click_1(object sender, EventArgs e)
        {
            FrmSalesReturnGST SalesReturn = new FrmSalesReturnGST();
            splitContainer1.Panel2.Controls.Clear();
            SalesReturn.TopLevel = false;
            SalesReturn.Parent = this.splitContainer1.Panel2;
            SalesReturn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesReturn);
            SalesReturn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesReturn.Width)) / 2), 0);
            SalesReturn.WindowState = FormWindowState.Normal;
            SalesReturn.StartPosition = FormStartPosition.CenterParent;
            SalesReturn.Show();
            SalesReturn.BringToFront();
             
        }

        private void RbnPurchasereturn_Click(object sender, EventArgs e)
        {
            frmPurchasereturn Purchasereturn = new frmPurchasereturn();
            splitContainer1.Panel2.Controls.Clear();
            Purchasereturn.TopLevel = false;
            Purchasereturn.Parent = this.splitContainer1.Panel2;
            Purchasereturn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Purchasereturn);
            Purchasereturn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Purchasereturn.Width)) / 2), 0);
            Purchasereturn.WindowState = FormWindowState.Normal;
            Purchasereturn.StartPosition = FormStartPosition.CenterParent;
            Purchasereturn.Show();
            Purchasereturn.BringToFront();
        }

        private void RbtnExportInvoice1_Click(object sender, EventArgs e)
        {

            FrmExportInvoice ExportInvoice = new FrmExportInvoice();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ExportInvoice.TopLevel = false;
            ExportInvoice.Parent = this.splitContainer1.Panel2;
            ExportInvoice.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ExportInvoice);
            ExportInvoice.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ExportInvoice.Width)) / 2), 0);
            ExportInvoice.WindowState = FormWindowState.Normal;
            ExportInvoice.StartPosition = FormStartPosition.CenterParent;
            ExportInvoice.Show();
            ExportInvoice.BringToFront();
        }

        private void RbtnARE1_Click_1(object sender, EventArgs e)
        {
            FrmARE1 ARE1 = new FrmARE1();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ARE1.TopLevel = false;
            ARE1.Parent = this.splitContainer1.Panel2;
            ARE1.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ARE1);
            ARE1.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ARE1.Width)) / 2), 0);
            ARE1.WindowState = FormWindowState.Normal;
            ARE1.StartPosition = FormStartPosition.CenterParent;
            ARE1.Show();
            ARE1.BringToFront();
        }

        private void RbtnCT3Entry_Click_1(object sender, EventArgs e)
        {
            FrmCT3Entry CT3Entry = new FrmCT3Entry();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CT3Entry.TopLevel = false;
            CT3Entry.Parent = this.splitContainer1.Panel2;
            CT3Entry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CT3Entry);
            CT3Entry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CT3Entry.Width)) / 2), 0);
            CT3Entry.WindowState = FormWindowState.Normal;
            CT3Entry.StartPosition = FormStartPosition.CenterParent;
            CT3Entry.Show();
            CT3Entry.BringToFront();
        }

        private void rbtnDespatchPlan_Click_1(object sender, EventArgs e)
        {
            FrmDespatchPlan DesPlan = new FrmDespatchPlan();

            splitContainer1.Panel2.Controls.Clear();
            DesPlan.TopLevel = false;
            DesPlan.Parent = this.splitContainer1.Panel2;
            DesPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DesPlan);
            DesPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DesPlan.Width)) / 2), 0);
            DesPlan.WindowState = FormWindowState.Normal;
            DesPlan.StartPosition = FormStartPosition.CenterParent;
            DesPlan.Show();
            DesPlan.BringToFront();
        }

       
        private void RsbnGraphicalReport_Click_1(object sender, EventArgs e)
        {

            FrmGraphicalreport SalesReturn = new FrmGraphicalreport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SalesReturn.TopLevel = false;
            SalesReturn.Parent = this.splitContainer1.Panel2;
            SalesReturn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesReturn);
            SalesReturn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesReturn.Width)) / 2), 0);
            SalesReturn.WindowState = FormWindowState.Normal;
            SalesReturn.StartPosition = FormStartPosition.CenterParent;
            SalesReturn.Show();
            SalesReturn.BringToFront();
        }

        private void RbtWOInvPnd_Click(object sender, EventArgs e)
        {
            FrmWOInvPndRpt WOInvPnd = new FrmWOInvPndRpt();
            splitContainer1.Panel2.Controls.Clear();
            WOInvPnd.TopLevel = false;
            WOInvPnd.Parent = this.splitContainer1.Panel2;
            WOInvPnd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WOInvPnd);
            WOInvPnd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WOInvPnd.Width)) / 2), 0);
            WOInvPnd.WindowState = FormWindowState.Normal;
            WOInvPnd.StartPosition = FormStartPosition.CenterParent;
            WOInvPnd.Show();
            WOInvPnd.BringToFront();
        }

        private void RbtSchDes_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SchDes.TopLevel = false;
            SchDes.Parent = this.splitContainer1.Panel2;
            SchDes.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SchDes);
            SchDes.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SchDes.Width)) / 2), 0);
            SchDes.WindowState = FormWindowState.Normal;
            SchDes.StartPosition = FormStartPosition.CenterParent;
            SchDes.Show();
            SchDes.BringToFront();
        }

        private void RbtnEnqQuotPnd_Click(object sender, EventArgs e)
        {
            EnquiryQuotPending Enqpnd = new EnquiryQuotPending();
            splitContainer1.Panel2.Controls.Clear();
            Enqpnd.TopLevel = false;
            Enqpnd.Parent = this.splitContainer1.Panel2;
            Enqpnd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Enqpnd);
            Enqpnd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Enqpnd.Width)) / 2), 0);
            Enqpnd.WindowState = FormWindowState.Normal;
            Enqpnd.StartPosition = FormStartPosition.CenterParent;
            Enqpnd.Show();
            Enqpnd.BringToFront(); 
        }

        private void RbtWorkOrderRpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtInvoiceRptNew_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtInvoiceJobCardTrack_Click(object sender, EventArgs e)
        {
            FrmInvoiceJobcardtrackRpt InvJobTrack = new FrmInvoiceJobcardtrackRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvJobTrack.TopLevel = false;
            InvJobTrack.Parent = this.splitContainer1.Panel2;
            InvJobTrack.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvJobTrack);
            InvJobTrack.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvJobTrack.Width)) / 2), 0);
            InvJobTrack.WindowState = FormWindowState.Normal;
            InvJobTrack.Show();
            InvJobTrack.BringToFront();
        }

        private void Rbtsalesreport_Click(object sender, EventArgs e)
        {
            SalesInvoiceReport InvoiceItemGraph = new SalesInvoiceReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtSalesMaster_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnbtnTarifRpt_Click(object sender, EventArgs e)
        {
            FrmTariffHeadReport TariffHeadReport = new FrmTariffHeadReport();
            splitContainer1.Panel2.Controls.Clear();
            TariffHeadReport.TopLevel = false;
            TariffHeadReport.Parent = this.splitContainer1.Panel2;
            TariffHeadReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TariffHeadReport);
            TariffHeadReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TariffHeadReport.Width)) / 2), 0);
            TariffHeadReport.WindowState = FormWindowState.Normal;
            TariffHeadReport.StartPosition = FormStartPosition.CenterParent;
            TariffHeadReport.Show();
            TariffHeadReport.BringToFront();
        }

        private void RbtnCustomerReceipt_Click(object sender, EventArgs e)
        {
        }

        private void RbtnInvoceAsnNoReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtFGTargetVsActual_Click(object sender, EventArgs e)
        {
            FrmFGTargetVsActual AsnUpload = new FrmFGTargetVsActual();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AsnUpload.TopLevel = false;
            AsnUpload.Parent = this.splitContainer1.Panel2;
            AsnUpload.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AsnUpload);
            AsnUpload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AsnUpload.Width)) / 2), 0);
            AsnUpload.WindowState = FormWindowState.Normal;
            AsnUpload.Show();
            AsnUpload.BringToFront();
        }

        private void RbtnInvoiceApproval_Click(object sender, EventArgs e)
        {
            FrmInvoiceApproval IA = new FrmInvoiceApproval();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            IA.TopLevel = false;
            IA.Parent = this.splitContainer1.Panel2;
            IA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IA);
            IA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IA.Width)) / 2), 0);
            IA.WindowState = FormWindowState.Normal;
            IA.Show();
            IA.BringToFront();
        }

        private void RBtnFactInvReport_Click_1(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("InvoiceRet", "Tbl_InvoiceHd1", "Reports\\InvoiceNew.rpt", "LocationCode", "Location Code", "Reports\\InvoiceNew.rpt", "", "", 0, "InvoiceDate", 0, 1, 0, "InvoiceNo", "Invoice No", "", "", 0, "Factory Invoice ", 1, "AccYear");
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

        private void RbtnCustomerWorkOrder_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustomerWO", "Tbl_CustPo1Hd", "Reports\\CustomerWo.rpt", "LocationCode", "Location Code", "Reports\\CustomerWo.rpt", "", "", 0, "WoDate", 0, 1, 0, "WoNo", "Work Order No", "", "", 0, "Work Order GST", 1, "AccYear");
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

        private void RbtnCustomerWorkOrderAmnd_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustomerWOAmd", "Tbl_WoAmdHd", "Reports\\CustomerWoAmd.rpt", "LocationCode", "Location Code", "Reports\\CustomerWoAmd.rpt", "", "", 0, "AmendmentDate", 0, 1, 0, "WoAmendmentNo", "Work Order Amendment No", "", "", 0, "Work Order Amendment GST", 1, "AccYear");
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

        private void RbtnCustomerSchedule_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustomerSch", "Tbl_SchMonthHd", "Reports\\CustomerSch.rpt", "LocationCode", "Location Code", "Reports\\CustomerSch.rpt", "", "", 0, "ScheduleDate", 0, 1, 0, "MonthSchNo", "Schedule No", "", "", 0, "Schedule", 1, "AccYear");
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

        private void RbtnCustomerScheduleAmnd_Click_1(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustomerSchAmd", "Tbl_SchAmdHd", "Reports\\CustSchAmd.rpt", "LocationCode", "Location Code", "Reports\\CustSchAmd.rpt", "", "", 0, "AmendmentDate", 0, 1, 0, "SchAmendmentNo", "Schedule Amendment No", "", "", 0, "Schedule Amendment", 1, "AccYear");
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

        private void RbtnAreREport_Click_1(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ARERPt", "Tbl_ARE1Hd", "Reports\\ARERPt.rpt", "SINo", "ARE No", "Reports\\ARERPt.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "ARE", 1, "AccYear");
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

        private void RBtnExpInvReport_Click_2(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ExportInvoice", "Tbl_ExportInvHd", "Reports\\ExportInvoice.rpt", "LocationCode", "Location Code", "Reports\\ExportInvoice.rpt", "", "", 0, "ExportInvoiceDt", 0, 1, 0, "ExportInvoiceNo", "ExPort Invoice No", "", "", 0, "Export Invoice", 1, "AccYear");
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

        private void RbtnPackingRpt_Click_2(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ExportPackingInvoice", "Tbl_ExportInvHd", "Reports\\PACKING SLIP.rpt", "LocationCode", "Location Code", "Reports\\PACKING SLIP.rpt", "", "", 0, "ExportInvoiceNo", 0, 1, 0, "ExportInvoiceNo", "ExPort Invoice No", "", "", 0, "Export Packing Slip", 1, "AccYear");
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

        private void RbtnDCDetails_Click_1(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("DC", "Tbl_DcHd", "Reports//DC.rpt", "LocCode", "Location Code", "Reports//DC.rpt", "", "", 0, "DCDt", 0, 1, 0, "DCNo", "Dc No", "", "", 0, "Delivery Challan", 1, "");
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

        private void RbtnDespatchPlaRbt_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Despatch Plan", "Tbl_DespatchPlanHd", "Reports//Despatch Plan.rpt", "PlanNo", "Plan No", "Reports//Despatch Plan.rpt", "", "", 0, "PlanDate", 0, 1, 0, "CustomerCode", "Customer Code", "", "", 0, "Despatch Plan", 1, "");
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

        private void RbtnCustomerEnquiry_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustomerEnquiry", "Tbl_EnquiryHd", "Reports\\CustomerEnquiry.rpt", "EnquiryNo", "Enquiry No", "Reports\\CustomerEnquiry.rpt", "EnquiryDate", "", 0, "EnquiryDate", 0, 0, 0, "", "", "", "", 0, "Enquiry", 1, "");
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

        private void RbtSalesMaster_Click_1(object sender, EventArgs e)
        {
            FrmSalesSummaryReport SalesSummary = new FrmSalesSummaryReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SalesSummary.TopLevel = false;
            SalesSummary.Parent = this.splitContainer1.Panel2;
            SalesSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesSummary);
            SalesSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesSummary.Width)) / 2), 0);
            SalesSummary.WindowState = FormWindowState.Normal;
            SalesSummary.Show();
            SalesSummary.BringToFront();
        }

        private void RbnSchduleSummary_Click_2(object sender, EventArgs e)
        {
          
            FrmScheduleSummary ScheduleSummaryReport = new FrmScheduleSummary();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ScheduleSummaryReport.TopLevel = false;
            ScheduleSummaryReport.Parent = this.splitContainer1.Panel2;
            ScheduleSummaryReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScheduleSummaryReport);
            ScheduleSummaryReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScheduleSummaryReport.Width)) / 2), 0);
            ScheduleSummaryReport.WindowState = FormWindowState.Normal;
            ScheduleSummaryReport.StartPosition = FormStartPosition.CenterParent;
            ScheduleSummaryReport.Show();
            ScheduleSummaryReport.BringToFront();

        }

        private void RbtWorkOrderRpt_Click_1(object sender, EventArgs e)
        {
            WorkOrderRpt OrderRpt = new WorkOrderRpt();
            splitContainer1.Panel2.Controls.Clear();
            OrderRpt.TopLevel = false;
            OrderRpt.Parent = this.splitContainer1.Panel2;
            OrderRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderRpt);
            OrderRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderRpt.Width)) / 2), 0);
            OrderRpt.WindowState = FormWindowState.Normal;
            OrderRpt.StartPosition = FormStartPosition.CenterParent;
            OrderRpt.Show();
            OrderRpt.BringToFront();
        }

        private void RbtInvoiceRptNew_Click_1(object sender, EventArgs e)
        {
            InvoiceReportNew InvoiceReportNew = new InvoiceReportNew();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceReportNew.TopLevel = false;
            InvoiceReportNew.Parent = this.splitContainer1.Panel2;
            InvoiceReportNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceReportNew);
            InvoiceReportNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceReportNew.Width)) / 2), 0);
            InvoiceReportNew.WindowState = FormWindowState.Normal;
            InvoiceReportNew.StartPosition = FormStartPosition.CenterParent;
            InvoiceReportNew.Show();
            InvoiceReportNew.BringToFront();
        }

        private void RbtnPartVsSalesRpt_Click_1(object sender, EventArgs e)
        {
          
            FrmPartSalesRpt PartVsSales = new FrmPartSalesRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PartVsSales.TopLevel = false;
            PartVsSales.Parent = this.splitContainer1.Panel2;
            PartVsSales.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartVsSales);
            PartVsSales.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartVsSales.Width)) / 2), 0);
            PartVsSales.WindowState = FormWindowState.Normal;
            PartVsSales.Show();
            PartVsSales.BringToFront();
        }

        private void RbBtnHundiGrnrpt_Click_2(object sender, EventArgs e)
        {
            FrmHundiGRNReport InvJobTrack = new FrmHundiGRNReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvJobTrack.TopLevel = false;
            InvJobTrack.Parent = this.splitContainer1.Panel2;
            InvJobTrack.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvJobTrack);
            InvJobTrack.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvJobTrack.Width)) / 2), 0);
            InvJobTrack.WindowState = FormWindowState.Normal;
            InvJobTrack.Show();
            InvJobTrack.BringToFront();
        }

      

        private void RbtnHundiGrnPndRpt_Click_2(object sender, EventArgs e)
        {
            FrmHundiGRNPendingReport InvoiceItemGraph = new FrmHundiGRNPendingReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnCustomizedReport_Click(object sender, EventArgs e)
        {
            FrmSalesCustomizedReporttMDI InvoiceItemGraph = new FrmSalesCustomizedReporttMDI();                                                           
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnFamilyMapping_Click(object sender, EventArgs e)
        {
            FrmFamilyMapping InvoiceItemGraph = new FrmFamilyMapping();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnHSN_Click(object sender, EventArgs e)
        {
            FrmTariffHeadReport InvoiceItemGraph = new FrmTariffHeadReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InvoiceItemGraph.TopLevel = false;
            InvoiceItemGraph.Parent = this.splitContainer1.Panel2;
            InvoiceItemGraph.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InvoiceItemGraph);
            InvoiceItemGraph.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InvoiceItemGraph.Width)) / 2), 0);
            InvoiceItemGraph.WindowState = FormWindowState.Normal;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnCustomerQuotation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustomerQuotation", "Tbl_QuotationHd", "Reports\\CustomerQuotation.rpt", "QuotationNo", "Quotation No", "Reports\\CustomerQuotation.rpt", "QuotationDate", "", 0, "QuotationDate", 0, 0, 0, "", "", "", "", 0, "Quotation", 1, "");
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

        private void RbtnPartMaster_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmNPDPartMaster NPDPartMaster = new FrmNPDPartMaster();
            splitContainer1.Panel2.Controls.Clear();
            NPDPartMaster.TopLevel = false;
            NPDPartMaster.Parent = this.splitContainer1.Panel2;
            NPDPartMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NPDPartMaster);
            NPDPartMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NPDPartMaster.Width)) / 2), 0);
            NPDPartMaster.WindowState = FormWindowState.Normal;
            NPDPartMaster.StartPosition = FormStartPosition.CenterParent;
            NPDPartMaster.Show();
            NPDPartMaster.BringToFront();
        }

        private void RbtnFeasibilityReview_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmFeasibilityReviewRep FeasibilityReviewRep = new FrmFeasibilityReviewRep();
            splitContainer1.Panel2.Controls.Clear();
            FeasibilityReviewRep.TopLevel = false;
            FeasibilityReviewRep.Parent = this.splitContainer1.Panel2;
            FeasibilityReviewRep.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FeasibilityReviewRep);
            FeasibilityReviewRep.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FeasibilityReviewRep.Width)) / 2), 0);
            FeasibilityReviewRep.WindowState = FormWindowState.Normal;
            FeasibilityReviewRep.StartPosition = FormStartPosition.CenterParent;
            FeasibilityReviewRep.Show();
            FeasibilityReviewRep.BringToFront();
        }

        private void RbtnQuotationApp_Click(object sender, EventArgs e)
        {
            ControlsMin();
            QuotationApproval FeasibilityReviewRep = new QuotationApproval();
            splitContainer1.Panel2.Controls.Clear();
            FeasibilityReviewRep.TopLevel = false;
            FeasibilityReviewRep.Parent = this.splitContainer1.Panel2;
            FeasibilityReviewRep.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FeasibilityReviewRep);
            FeasibilityReviewRep.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FeasibilityReviewRep.Width)) / 2), 0);
            FeasibilityReviewRep.WindowState = FormWindowState.Normal;
            FeasibilityReviewRep.StartPosition = FormStartPosition.CenterParent;
            FeasibilityReviewRep.Show();
            FeasibilityReviewRep.BringToFront();
        }

        private void RbtnFinishedcategory_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FinishedGoodCategory FeasibilityReviewRep = new FinishedGoodCategory();
            splitContainer1.Panel2.Controls.Clear();
            FeasibilityReviewRep.TopLevel = false;
            FeasibilityReviewRep.Parent = this.splitContainer1.Panel2;
            FeasibilityReviewRep.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FeasibilityReviewRep);
            FeasibilityReviewRep.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FeasibilityReviewRep.Width)) / 2), 0);
            FeasibilityReviewRep.WindowState = FormWindowState.Normal;
            FeasibilityReviewRep.StartPosition = FormStartPosition.CenterParent;
            FeasibilityReviewRep.Show();
            FeasibilityReviewRep.BringToFront();
        }

        private void RbtnEnquiryBOM_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmBomEnquiry BomEnquiry = new FrmBomEnquiry();
            splitContainer1.Panel2.Controls.Clear();
            BomEnquiry.TopLevel = false;
            BomEnquiry.Parent = this.splitContainer1.Panel2;
            BomEnquiry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BomEnquiry);
            BomEnquiry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BomEnquiry.Width)) / 2), 0);
            BomEnquiry.WindowState = FormWindowState.Normal;
            BomEnquiry.StartPosition = FormStartPosition.CenterParent;
            BomEnquiry.Show();
            BomEnquiry.BringToFront();
        }

        private void RbtnFeasibility_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmFeasibilityRegister BomEnquiry = new FrmFeasibilityRegister();
            splitContainer1.Panel2.Controls.Clear();
            BomEnquiry.TopLevel = false;
            BomEnquiry.Parent = this.splitContainer1.Panel2;
            BomEnquiry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BomEnquiry);
            BomEnquiry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BomEnquiry.Width)) / 2), 0);
            BomEnquiry.WindowState = FormWindowState.Normal;
            BomEnquiry.StartPosition = FormStartPosition.CenterParent;
            BomEnquiry.Show();
            BomEnquiry.BringToFront();
        }

        private void RbtnSalesDashboard_Click(object sender, EventArgs e)
        {

            FrmStorageLocationRpt InvoiceItemGraph = new FrmStorageLocationRpt();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnContactReview_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmContactReview BomEnquiry = new FrmContactReview();
            splitContainer1.Panel2.Controls.Clear();
            BomEnquiry.TopLevel = true;
            BomEnquiry.Dock = DockStyle.None;
            BomEnquiry.StartPosition = FormStartPosition.CenterScreen;
            BomEnquiry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Height) - Convert.ToInt32(BomEnquiry.Height)) / 2), 0);
            BomEnquiry.WindowState = FormWindowState.Maximized;
            BomEnquiry.Height = Convert.ToInt32(splitContainer1.ClientSize.Height);
            //BomEnquiry.Width = 723;
            BomEnquiry.Show();
            BomEnquiry.BringToFront();
        }

        private void RbtnTurnoverCostRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            InvoiceCostingReport CostingReport = new InvoiceCostingReport();
            splitContainer1.Panel2.Controls.Clear();
            CostingReport.TopLevel = false;
            CostingReport.Parent = this.splitContainer1.Panel2;
            CostingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostingReport);
            CostingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostingReport.Width)) / 2), 0);
            CostingReport.WindowState = FormWindowState.Normal;
            CostingReport.StartPosition = FormStartPosition.CenterParent;
            CostingReport.Show();
            CostingReport.BringToFront();
        }

        private void RbtnCertificationList_Click(object sender, EventArgs e)
        {
            ControlsMin();
            CertificationList CostingReport = new CertificationList();
            splitContainer1.Panel2.Controls.Clear();
            CostingReport.TopLevel = false;
            CostingReport.Parent = this.splitContainer1.Panel2;
            CostingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostingReport);
            CostingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostingReport.Width)) / 2), 0);
            CostingReport.WindowState = FormWindowState.Normal;
            CostingReport.StartPosition = FormStartPosition.CenterParent;
            CostingReport.Show();
            CostingReport.BringToFront();

        }

        private void RbtnEnqFlowprocess_Click(object sender, EventArgs e)
        {
            ControlsMin();

            FrmFlowProcessEnquiry FlowProcessEnquiry = new FrmFlowProcessEnquiry();
            splitContainer1.Panel2.Controls.Clear();
            FlowProcessEnquiry.TopLevel = false;
            FlowProcessEnquiry.Parent = this.splitContainer1.Panel2;
            FlowProcessEnquiry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FlowProcessEnquiry);
            FlowProcessEnquiry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FlowProcessEnquiry.Width)) / 2), 0);
            FlowProcessEnquiry.WindowState = FormWindowState.Normal;
            FlowProcessEnquiry.StartPosition = FormStartPosition.CenterParent;
            FlowProcessEnquiry.Show();
            FlowProcessEnquiry.BringToFront();
        }

        private void RbtnEnquiryDahboard_Click(object sender, EventArgs e)
        {
            FrmEnquiryDashboard InvoiceItemGraph = new FrmEnquiryDashboard();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnQuantityMis_Click(object sender, EventArgs e)
        {
            ControlsMin();
            QuantityMIS QuantityReport = new QuantityMIS();
            splitContainer1.Panel2.Controls.Clear();
            QuantityReport.TopLevel = false;
            QuantityReport.Parent = this.splitContainer1.Panel2;
            QuantityReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QuantityReport);
            QuantityReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QuantityReport.Width)) / 2), 0);
            QuantityReport.WindowState = FormWindowState.Normal;
            QuantityReport.StartPosition = FormStartPosition.CenterParent;
            QuantityReport.Show();
            QuantityReport.BringToFront();
        }

        private void RbtnItemSpec_Click(object sender, EventArgs e)
        {
            ControlsMin();
            ItemSpec CostingReport = new ItemSpec();
            splitContainer1.Panel2.Controls.Clear();
            CostingReport.TopLevel = false;
            CostingReport.Parent = this.splitContainer1.Panel2;
            CostingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostingReport);
            CostingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostingReport.Width)) / 2), 0);
            CostingReport.WindowState = FormWindowState.Normal;
            CostingReport.StartPosition = FormStartPosition.CenterParent;
            CostingReport.Show();
            CostingReport.BringToFront();
        }

        private void RbtnPacking_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Packing List", "Tbl_Packingsliphd", "Reports\\PackingList.rpt", "LocationCode", "Location Code", "Reports\\PackingList.rpt", "", "", 0, "EntryNo", 0, 1, 0, "EntryNo", "Entry No", "", "", 0, "Packing List", 1, "AccYear");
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

        private void RbtnOrderReview_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Order Review", "Tbl_ContactReview", "Reports\\OrderReview.rpt", "LocationCode", "Location Code", "Reports\\OrderReview.rpt", "", "", 0, "WoNo", 0, 1, 0, "WoNo", "Wo No", "", "", 0, "Order Review", 1, "AccYear");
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

        private void RbtnpackingSLip_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPackingListNew CostingReport = new FrmPackingListNew();
            splitContainer1.Panel2.Controls.Clear();
            CostingReport.TopLevel = false;
            CostingReport.Parent = this.splitContainer1.Panel2;
            CostingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostingReport);
            CostingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostingReport.Width)) / 2), 0);
            CostingReport.WindowState = FormWindowState.Normal;
            CostingReport.StartPosition = FormStartPosition.CenterParent;
            CostingReport.Show();
            CostingReport.BringToFront();
        }

        private void RbtnEnquiryNew_Click(object sender, EventArgs e)
        {            
            ControlsMin();
            FrmEnquiryReportNew CostingReport = new FrmEnquiryReportNew();
            splitContainer1.Panel2.Controls.Clear();
            CostingReport.TopLevel = false;
            CostingReport.Parent = this.splitContainer1.Panel2;
            CostingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostingReport);
            CostingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostingReport.Width)) / 2), 0);
            CostingReport.WindowState = FormWindowState.Normal;
            CostingReport.StartPosition = FormStartPosition.CenterParent;
            CostingReport.Show();
            CostingReport.BringToFront();
        }

        private void RbtnMachineStatus_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmMachineStatusRpt CostingReport = new FrmMachineStatusRpt();
            splitContainer1.Panel2.Controls.Clear();
            CostingReport.TopLevel = false;
            CostingReport.Parent = this.splitContainer1.Panel2;
            CostingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostingReport);
            CostingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostingReport.Width)) / 2), 0);
            CostingReport.WindowState = FormWindowState.Normal;
            CostingReport.StartPosition = FormStartPosition.CenterParent;
            CostingReport.Show();
            CostingReport.BringToFront();
        }

        private void RbtnDesignReg_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmDesignRegister CostingReport = new FrmDesignRegister();
            splitContainer1.Panel2.Controls.Clear();
            CostingReport.TopLevel = false;
            CostingReport.Parent = this.splitContainer1.Panel2;
            CostingReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostingReport);
            CostingReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostingReport.Width)) / 2), 0);
            CostingReport.WindowState = FormWindowState.Normal;
            CostingReport.StartPosition = FormStartPosition.CenterParent;
            CostingReport.Show();
            CostingReport.BringToFront();
        }

        private void RbtnDesignApproval_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmToolApproval ToolApproval = new FrmToolApproval();
            splitContainer1.Panel2.Controls.Clear();
            ToolApproval.TopLevel = false;
            ToolApproval.Parent = this.splitContainer1.Panel2;
            ToolApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolApproval);
            ToolApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolApproval.Width)) / 2), 0);
            ToolApproval.WindowState = FormWindowState.Normal;
            ToolApproval.StartPosition = FormStartPosition.CenterParent;
            ToolApproval.Show();
            ToolApproval.BringToFront();
        }

        private void RbtnInvoicePendingDetails_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmInvoicePopUp ToolApproval = new FrmInvoicePopUp();
            splitContainer1.Panel2.Controls.Clear();
            ToolApproval.TopLevel = false;
            ToolApproval.Parent = this.splitContainer1.Panel2;
            ToolApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolApproval);
            ToolApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolApproval.Width)) / 2), 0);
            ToolApproval.WindowState = FormWindowState.Normal;
            ToolApproval.StartPosition = FormStartPosition.CenterParent;
            ToolApproval.Show();
            ToolApproval.BringToFront();
        }

        private void Rbtn_OutstandingBills_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmOutstandingBills OutstandingBills = new FrmOutstandingBills();
            splitContainer1.Panel2.Controls.Clear();
            OutstandingBills.TopLevel = false;
            OutstandingBills.Parent = this.splitContainer1.Panel2;
            OutstandingBills.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OutstandingBills);
            OutstandingBills.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OutstandingBills.Width)) / 2), 0);
            OutstandingBills.WindowState = FormWindowState.Normal;
            OutstandingBills.StartPosition = FormStartPosition.CenterParent;
            OutstandingBills.Show();
            OutstandingBills.BringToFront();
        }

        private void RbtnCustomerEnquiryAss_Click(object sender, EventArgs e)
        {
            ControlsMin();
            CustomerEnquiryAssigning OutstandingBills = new CustomerEnquiryAssigning();
            splitContainer1.Panel2.Controls.Clear();
            OutstandingBills.TopLevel = false;
            OutstandingBills.Parent = this.splitContainer1.Panel2;
            OutstandingBills.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OutstandingBills);
            OutstandingBills.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OutstandingBills.Width)) / 2), 0);
            OutstandingBills.WindowState = FormWindowState.Normal;
            OutstandingBills.StartPosition = FormStartPosition.CenterParent;
            OutstandingBills.Show();
            OutstandingBills.BringToFront();
        }

        private void RbnEnquiryReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmEnquiryReport EnquiryReportNew = new FrmEnquiryReport();
            splitContainer1.Panel2.Controls.Clear();
            EnquiryReportNew.TopLevel = false;
            EnquiryReportNew.Parent = this.splitContainer1.Panel2;
            EnquiryReportNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EnquiryReportNew);
            EnquiryReportNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EnquiryReportNew.Width)) / 2), 0);
            EnquiryReportNew.WindowState = FormWindowState.Normal;
            EnquiryReportNew.StartPosition = FormStartPosition.CenterParent;
            EnquiryReportNew.Show();
            EnquiryReportNew.BringToFront();
        }

        private void rbnquotationReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmQuotationReport QuotationReport = new FrmQuotationReport();
            splitContainer1.Panel2.Controls.Clear();
            QuotationReport.TopLevel = false;
            QuotationReport.Parent = this.splitContainer1.Panel2;
            QuotationReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QuotationReport);
            QuotationReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QuotationReport.Width)) / 2), 0);
            QuotationReport.WindowState = FormWindowState.Normal;
            QuotationReport.StartPosition = FormStartPosition.CenterParent;
            QuotationReport.Show();
            QuotationReport.BringToFront();
        }

        private void RbtnApprovalReverseProcess_Click(object sender, EventArgs e)
        {
            ControlsMin();
            ApprovalReverseProcess ApprovalReverse = new ApprovalReverseProcess();
            splitContainer1.Panel2.Controls.Clear();
            ApprovalReverse.TopLevel = false;
            ApprovalReverse.Parent = this.splitContainer1.Panel2;
            ApprovalReverse.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ApprovalReverse);
            ApprovalReverse.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ApprovalReverse.Width)) / 2), 0);
            ApprovalReverse.WindowState = FormWindowState.Normal;
            ApprovalReverse.StartPosition = FormStartPosition.CenterParent;
            ApprovalReverse.Show();
            ApprovalReverse.BringToFront();
        }

        private void RbtnProdPlan_Click(object sender, EventArgs e)
        {
            FrmToolFlowProcessDash InvoiceItemGraph = new FrmToolFlowProcessDash();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbtnCatMast_Click(object sender, EventArgs e)
        {            
            ControlsMin();
            FrmCatMaster ApprovalReverse = new FrmCatMaster();
            splitContainer1.Panel2.Controls.Clear();
            ApprovalReverse.TopLevel = false;
            ApprovalReverse.Parent = this.splitContainer1.Panel2;
            ApprovalReverse.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ApprovalReverse);
            ApprovalReverse.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ApprovalReverse.Width)) / 2), 0);
            ApprovalReverse.WindowState = FormWindowState.Normal;
            ApprovalReverse.StartPosition = FormStartPosition.CenterParent;
            ApprovalReverse.Show();
            ApprovalReverse.BringToFront();
        }

        private void RbtnJSonInvoice_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmJsonInvoice JsonInvoice = new FrmJsonInvoice();
            splitContainer1.Panel2.Controls.Clear();
            JsonInvoice.TopLevel = false;
            JsonInvoice.Parent = this.splitContainer1.Panel2;
            JsonInvoice.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JsonInvoice);
            JsonInvoice.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JsonInvoice.Width)) / 2), 0);
            JsonInvoice.WindowState = FormWindowState.Normal;
            JsonInvoice.StartPosition = FormStartPosition.CenterParent;
            JsonInvoice.Show();
            JsonInvoice.BringToFront();
        }

        private void RbtnCust_Click(object sender, EventArgs e)
        {

        }

        private void RbtnCustNotSaleItemMap_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCustNotSaleItemMap JsonInvoice = new FrmCustNotSaleItemMap();
            splitContainer1.Panel2.Controls.Clear();
            JsonInvoice.TopLevel = false;
            JsonInvoice.Parent = this.splitContainer1.Panel2;
            JsonInvoice.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JsonInvoice);
            JsonInvoice.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JsonInvoice.Width)) / 2), 0);
            JsonInvoice.WindowState = FormWindowState.Normal;
            JsonInvoice.StartPosition = FormStartPosition.CenterParent;
            JsonInvoice.Show();
            JsonInvoice.BringToFront();
        }

        private void RbtnTenSchReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmTentativeSchRpt TentativeSchRpt = new FrmTentativeSchRpt();
            splitContainer1.Panel2.Controls.Clear();
            TentativeSchRpt.TopLevel = false;
            TentativeSchRpt.Parent = this.splitContainer1.Panel2;
            TentativeSchRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TentativeSchRpt);
            TentativeSchRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TentativeSchRpt.Width)) / 2), 0);
            TentativeSchRpt.WindowState = FormWindowState.Normal;
            TentativeSchRpt.StartPosition = FormStartPosition.CenterParent;
            TentativeSchRpt.Show();
            TentativeSchRpt.BringToFront();

        }

        private void SalesDashBoard_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmSalesDashboardRpt dashBoard = new FrmSalesDashboardRpt();
            //splitContainer1.Panel2.Controls.Clear();
            //dashBoard.TopLevel = false;
            //dashBoard.Parent = this.splitContainer1.Panel2;
            //dashBoard.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(dashBoard);
            //dashBoard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(dashBoard.Width)) / 2), 0);
            //dashBoard.WindowState = FormWindowState.Normal;
            //dashBoard.StartPosition = FormStartPosition.CenterParent;
            //dashBoard.Show();
            //dashBoard.BringToFront();

            FrmSalesDashboardRpt dashBoard = new FrmSalesDashboardRpt();
            dashBoard.WindowState = FormWindowState.Maximized;
            dashBoard.Show();
            dashBoard.BringToFront();



  

        }


        private void RbtnEnquiryRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmEnquiry  EnquiryRpt = new FrmEnquiry();
            splitContainer1.Panel2.Controls.Clear();
            EnquiryRpt.TopLevel = false;
            EnquiryRpt.Parent = this.splitContainer1.Panel2;
            EnquiryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EnquiryRpt);
            EnquiryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EnquiryRpt.Width)) / 2), 0);
            EnquiryRpt.WindowState = FormWindowState.Normal;
            EnquiryRpt.StartPosition = FormStartPosition.CenterParent;
            EnquiryRpt.Show();
            EnquiryRpt.BringToFront();

        }

        private void RbtnQuotation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            Frmquotation quotation = new Frmquotation();
            splitContainer1.Panel2.Controls.Clear();
            quotation.TopLevel = false;
            quotation.Parent = this.splitContainer1.Panel2;
            quotation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(quotation);
            quotation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(quotation.Width)) / 2), 0);
            quotation.WindowState = FormWindowState.Normal;
            quotation.StartPosition = FormStartPosition.CenterParent;
            quotation.Show();
            quotation.BringToFront();
           
        }

        private void RbtnSACDashbrdrpt_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //FrmSacDashBoard sacdashBoard = new FrmSacDashBoard();
            //splitContainer1.Panel2.Controls.Clear();
            //sacdashBoard.TopLevel = false;
            //sacdashBoard.Parent = this.splitContainer1.Panel2;
            //sacdashBoard.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(sacdashBoard);
            //sacdashBoard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(sacdashBoard.Width)) / 2), 0);
            //sacdashBoard.WindowState = FormWindowState.Normal;
            //sacdashBoard.StartPosition = FormStartPosition.CenterParent;
            //sacdashBoard.Show();
            //sacdashBoard.BringToFront();



            FrmSacDashBoard sacdashBoard = new FrmSacDashBoard();
            sacdashBoard.WindowState = FormWindowState.Maximized;
            sacdashBoard.Show();
            sacdashBoard.BringToFront();


        }

        private void RbtnPlanReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPlanSummaryReport EnquiryRpt = new FrmPlanSummaryReport();
            splitContainer1.Panel2.Controls.Clear();
            EnquiryRpt.TopLevel = false;
            EnquiryRpt.Parent = this.splitContainer1.Panel2;
            EnquiryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EnquiryRpt);
            EnquiryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EnquiryRpt.Width)) / 2), 0);
            EnquiryRpt.WindowState = FormWindowState.Normal;
            EnquiryRpt.StartPosition = FormStartPosition.CenterParent;
            EnquiryRpt.Show();
            EnquiryRpt.BringToFront();
        }

        private void Rbtn_OrderAcceptance_Click(object sender, EventArgs e)
        {
            FrmOrderAcceptance OrderAcceptance = new FrmOrderAcceptance();
            splitContainer1.Panel2.Controls.Clear();
            OrderAcceptance.TopLevel = false;
            OrderAcceptance.Parent = this.splitContainer1.Panel2;
            OrderAcceptance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderAcceptance);
            OrderAcceptance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderAcceptance.Width)) / 2), 0);
            OrderAcceptance.WindowState = FormWindowState.Normal;
            OrderAcceptance.StartPosition = FormStartPosition.CenterParent;
            OrderAcceptance.Show();
            OrderAcceptance.BringToFront();
        }

        private void RbtnPlanFailureReport_Click(object sender, EventArgs e)
        {
            FrmDespatchFailureReport OrderAcceptance = new FrmDespatchFailureReport();
            splitContainer1.Panel2.Controls.Clear();
            OrderAcceptance.TopLevel = false;
            OrderAcceptance.Parent = this.splitContainer1.Panel2;
            OrderAcceptance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderAcceptance);
            OrderAcceptance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderAcceptance.Width)) / 2), 0);
            OrderAcceptance.WindowState = FormWindowState.Normal;
            OrderAcceptance.StartPosition = FormStartPosition.CenterParent;
            OrderAcceptance.Show();
            OrderAcceptance.BringToFront();
        }

        private void RbtnOrderAcceptance_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("OrderAcceptance", "Tbl_OrderAcceptance", "Reports\\OrderAcceptance.rpt", "LocationCode", "Location Code", "Reports\\OrderAcceptance.rpt", "", "", 0, "OrderDate", 0, 1, 0, "OrderNo", "Order No", "", "", 0, "Order Acceptance", 1, "AccYear");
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

        private void RbtnCustomerVsDocument_Click(object sender, EventArgs e)
        {

            FrmCustomerVsDocument OrderAcceptance = new FrmCustomerVsDocument();
            splitContainer1.Panel2.Controls.Clear();
            OrderAcceptance.TopLevel = false;
            OrderAcceptance.Parent = this.splitContainer1.Panel2;
            OrderAcceptance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderAcceptance);
            OrderAcceptance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderAcceptance.Width)) / 2), 0);
            OrderAcceptance.WindowState = FormWindowState.Normal;
            OrderAcceptance.StartPosition = FormStartPosition.CenterParent;
            OrderAcceptance.Show();
            OrderAcceptance.BringToFront();
        }

        private void RbtnDespatchPlanUpload_Click(object sender, EventArgs e)
        {
            FrmDespatchPlanUpload OrderAcceptance = new FrmDespatchPlanUpload();
            splitContainer1.Panel2.Controls.Clear();
            OrderAcceptance.TopLevel = false;
            OrderAcceptance.Parent = this.splitContainer1.Panel2;
            OrderAcceptance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderAcceptance);
            OrderAcceptance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderAcceptance.Width)) / 2), 0);
            OrderAcceptance.WindowState = FormWindowState.Normal;
            OrderAcceptance.StartPosition = FormStartPosition.CenterParent;
            OrderAcceptance.Show();
            OrderAcceptance.BringToFront();
        }

        private void RbtnDespatchplanRelease_Click(object sender, EventArgs e)
        {
            FrmDespatchPlanReleaseNote OrderAcceptance = new FrmDespatchPlanReleaseNote();
            splitContainer1.Panel2.Controls.Clear();
            OrderAcceptance.TopLevel = false;
            OrderAcceptance.Parent = this.splitContainer1.Panel2;
            OrderAcceptance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderAcceptance);
            OrderAcceptance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderAcceptance.Width)) / 2), 0);
            OrderAcceptance.WindowState = FormWindowState.Normal;
            OrderAcceptance.StartPosition = FormStartPosition.CenterParent;
            OrderAcceptance.Show();
            OrderAcceptance.BringToFront();
        }

        private void RbtnDocumentMaster_Click(object sender, EventArgs e)
        {

            FrmDocument OrderAcceptance = new FrmDocument();
            splitContainer1.Panel2.Controls.Clear();
            OrderAcceptance.TopLevel = false;
            OrderAcceptance.Parent = this.splitContainer1.Panel2;
            OrderAcceptance.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OrderAcceptance);
            OrderAcceptance.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OrderAcceptance.Width)) / 2), 0);
            OrderAcceptance.WindowState = FormWindowState.Normal;
            OrderAcceptance.StartPosition = FormStartPosition.CenterParent;
            OrderAcceptance.Show();
            OrderAcceptance.BringToFront();
        }

        private void Rbtn_SalesRegister_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("OrderAcceptance", "Tbl_OrderAcceptance", "Reports\\OrderAcceptance.rpt", "LocationCode", "Location Code", "Reports\\OrderAcceptance.rpt", "", "", 0, "OrderDate", 0, 1, 0, "OrderNo", "Order No", "", "", 0, "Order Acceptance", 1, "AccYear");
            ReportAssign("SalesRet", "tbl_salesreturnHd", "Reports\\salesreturnwarRpt.rpt", "LocationCode", "Location Code", "Reports\\salesreturnwarRpt.rpt", "", "", 0, "SalesReturnDate", 0, 1, 0, "SalesReturnNo", "SalesReturn No", "", "", 0, "Sales Return", 1, "AccYear");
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

        private void RbtnSummaryReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnSalesReturnReport_Click(object sender, EventArgs e)
        {
            FrmSalesReturnReport SalesReturnReport = new FrmSalesReturnReport();
            splitContainer1.Panel2.Controls.Clear();
            SalesReturnReport.TopLevel = false;
            SalesReturnReport.Parent = this.splitContainer1.Panel2;
            SalesReturnReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SalesReturnReport);
            SalesReturnReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SalesReturnReport.Width)) / 2), 0);
            SalesReturnReport.WindowState = FormWindowState.Normal;
            SalesReturnReport.StartPosition = FormStartPosition.CenterParent;
            SalesReturnReport.Show();
            SalesReturnReport.BringToFront();
        }

        private void RbtnDeliveryChallenSummaryReport_Click(object sender, EventArgs e)
        {
            DeliveryChallenSummaryReport DeliveryChallenSummaryReport = new DeliveryChallenSummaryReport();
            splitContainer1.Panel2.Controls.Clear();
            DeliveryChallenSummaryReport.TopLevel = false;
            DeliveryChallenSummaryReport.Parent = this.splitContainer1.Panel2;
            DeliveryChallenSummaryReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DeliveryChallenSummaryReport);
            DeliveryChallenSummaryReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DeliveryChallenSummaryReport.Width)) / 2), 0);
            DeliveryChallenSummaryReport.WindowState = FormWindowState.Normal;
            DeliveryChallenSummaryReport.StartPosition = FormStartPosition.CenterParent;
            DeliveryChallenSummaryReport.Show();
            DeliveryChallenSummaryReport.BringToFront();
        }

        //private void InvoiceEwayBill_Click(object sender, EventArgs e)
        //{
 
        //}

        private void rbtnautoewb_Click(object sender, EventArgs e)
        {
            frmAutoEWB EwbBillReport = new frmAutoEWB();
            splitContainer1.Panel2.Controls.Clear();
            EwbBillReport.TopLevel = false;
            EwbBillReport.Parent = this.splitContainer1.Panel2;
            EwbBillReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EwbBillReport);
            EwbBillReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EwbBillReport.Width)) / 2), 0);
            EwbBillReport.WindowState = FormWindowState.Normal;
            EwbBillReport.StartPosition = FormStartPosition.CenterParent;
            EwbBillReport.Show();
            EwbBillReport.BringToFront();

        }

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
            FrmCostEstimationNew CostEstimationNew = new FrmCostEstimationNew();
            splitContainer1.Panel2.Controls.Clear();
            CostEstimationNew.TopLevel = false;
            CostEstimationNew.Parent = this.splitContainer1.Panel2;
            CostEstimationNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostEstimationNew);
            CostEstimationNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostEstimationNew.Width)) / 2), 0);
            CostEstimationNew.WindowState = FormWindowState.Normal;
            CostEstimationNew.StartPosition = FormStartPosition.CenterParent;
            CostEstimationNew.Show();
            CostEstimationNew.BringToFront();
        }

        private void RbtnCostEstimation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            // ReportAssign("SalesRet", "tbl_salesreturnHd", "Reports\\salesreturnwarRpt.rpt", "LocationCode", "Location Code", "Reports\\salesreturnwarRpt.rpt", "", "", 0, "SalesReturnDate", 0, 1, 0, "SalesReturnNo", "SalesReturn No", "", "", 0, "Sales Return", 1, "AccYear");
            ReportAssign("CostEstimation", "tbl_costesthd", "Reports\\CostEstimation.rpt", "CostEstimationNo", "CostEstimation No", "Reports\\CostEstimation.rpt", "CostEstimationDate", "", 0, "CostEstimationDate", 0, 0, 0, "", "", "", "", 0, "Cost Estimation", 1, "");
            //  ReportAssign("CustomerEnquiry", "Tbl_EnquiryHd", "Reports\\CustomerEnquiry.rpt", "EnquiryNo", "Enquiry No", "Reports\\CustomerEnquiry.rpt", "EnquiryDate", "", 0, "EnquiryDate", 0, 0, 0, "", "", "", "", 0, "Customer Enquiry Details", 1, "");
            //ReportAssign("CostEstimation", "Tbl_CostEstimationHd", "Reports\\CostEstimation.rpt", "", "", "Reports\\CostEstimation.rpt", "", "", 0, "CostEstimationDate", 0, 1, 0, "CostEstimationNo", "CostEstimation No", "", "", 0, "Cost Estimation", 1, "AccYear");
            // ReportAssign("CostEstimation", "Tbl_CostEstimationHd", "Reports\\CostEstimation.rpt", "LocationCode", "Location Code", "Reports\\CostEstimation.rpt", "CostEstimationDate", "", 0, "CostEstimationDate", 0, 0, 0, "", "", "", "", 0, "Customer Enquiry Details", 1, "");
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

        private void ribbonButton2_Click(object sender, EventArgs e)
        {
            Eway EwayReport = new Eway();
            splitContainer1.Panel2.Controls.Clear();
            EwayReport.TopLevel = false;
            EwayReport.Parent = this.splitContainer1.Panel2;
            EwayReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EwayReport);
            EwayReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EwayReport.Width)) / 2), 0);
            EwayReport.WindowState = FormWindowState.Normal;
            EwayReport.StartPosition = FormStartPosition.CenterParent;
            EwayReport.Show();
            EwayReport.BringToFront();
        }

    

        

       

        
    }
}
