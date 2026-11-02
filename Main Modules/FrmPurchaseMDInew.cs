using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Configuration;
using System.Timers;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmPurchaseMDInew : Form
    {
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();

        FrmSubconOprMap SubconOprMap = new FrmSubconOprMap();
        FrmPurIndent PurIndent = new FrmPurIndent();
    
        FrmSCPOAmd SCPOAmd = new FrmSCPOAmd();
        FrmMRP MRP = new FrmMRP();
        FrmRepNew Repnew = new FrmRepNew();
        FrmReport Report = new FrmReport();
      
       public FrmPurchaseMDInew()
        {
            InitializeComponent();
            SW.Readinifile();
            //ToolLblVer.Text = MdlAuto.ini_Version;
            //ToolLblRel.Text = MdlAuto.ini_Release;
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
            
                    
            PurIndent.Hide();
         
                       
            MRP.Hide();
         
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
                            catch (Exception ex)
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

        private void FrmPurchaseMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Purchase -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance =( RbnPurchase.Height - 8);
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
            for (int i = 0; i <= RbnPurchase.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnPurchase.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = false;

                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSupplierPO")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSupplierPO);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnServicepo")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnServicepo);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "Rbtnnewscreens")
                        {
                            SW.SplitbuttonVisibleFalse(Rbtnnewscreens);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "rbnbtnPOSchedule")
                        {
                            SW.SplitbuttonVisibleFalse(rbnbtnPOSchedule);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSubContractorPO")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSubContractorPO);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "rbnbtnSCSchedule")
                        {
                            SW.SplitbuttonVisibleFalse(rbnbtnSCSchedule);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnItem")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnItem);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnVendor")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnVendor);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnRM")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnRM);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnGroupMaster")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnGroupMaster);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnMasterReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnMasterReport);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnScreenPrintReport);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSummaryReport);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnPendingReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnPendingReport);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "Rbtnothers")
                        {
                            SW.SplitbuttonVisibleFalse(Rbtnothers);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnServicepo")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnServicepo);
                        }
                        
                        
                        
                    }
                    else if (RbnPurchase.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnPurchase.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "","Purchase","");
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
                        
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSupplierPO")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSupplierPO,Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnServicepo")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnServicepo, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "Rbtnnewscreens")
                        {
                            SW.SplitbuttonVisibleTrue(Rbtnnewscreens, Dt);
                        }
                            else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "rbnbtnPOSchedule")
                        {
                            SW.SplitbuttonVisibleTrue(rbnbtnPOSchedule,Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSubContractorPO")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSubContractorPO,Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "rbnbtnSCSchedule")
                        {
                            SW.SplitbuttonVisibleTrue(rbnbtnSCSchedule,Dt);
                        }
                       // else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSupplier")
                       // {
                       //     SW.SplitbuttonVisibleTrue(RbtnSupplier,Dt);
                       // }
                       //else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RsbtnSubcontractor")
                       // {
                       //     SW.SplitbuttonVisibleTrue(RsbtnSubcontractor,Dt);
                       // }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnRM")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnRM, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSupplierPO")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSupplierPO, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnServicepo")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnServicepo, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "Rbtnnewscreens")
                        {
                            SW.SplitbuttonVisibleTrue(Rbtnnewscreens, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "rbnbtnPOSchedule")
                        {
                            SW.SplitbuttonVisibleTrue(rbnbtnPOSchedule, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSubContractorPO")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSubContractorPO, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "rbnbtnSCSchedule")
                        {
                            SW.SplitbuttonVisibleTrue(rbnbtnSCSchedule, Dt);
                        }
                        //else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        //{
                        //    SW.SplitbuttonVisibleTrue(ribbonSplitButton1, Dt);
                        //}
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnGroupMaster")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnGroupMaster, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnItem")
                         {
                             SW.SplitbuttonVisibleTrue(RbtnItem, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnVendor")
                         {
                             SW.SplitbuttonVisibleTrue(RbtnVendor, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSc")
                         {
                             SW.SplitbuttonVisibleTrue(RbtnSc, Dt);
                        }
                        //else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnElectrical")
                        // {
                        //     SW.SplitbuttonVisibleTrue(RbtnElectrical, Dt);
                        //}
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnMasterReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMasterReport, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnScreenPrintReport, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnSummaryReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSummaryReport, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnPendingReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnPendingReport, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "Rbtnothers")
                        {
                            SW.SplitbuttonVisibleTrue(Rbtnothers, Dt);
                        }
                        else if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnServicepo")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnServicepo, Dt);
                        }
                        
                        
                        
                        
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

       

      

        private void RbtnVendorItemmap_Click(object sender, EventArgs e)
        {
            FrmVendorItemMap itemmap = new FrmVendorItemMap();
            splitContainer1.Panel2.Controls.Clear();
            itemmap.TopLevel = false;
            itemmap.Parent = this.splitContainer1.Panel2;
            itemmap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(itemmap);
            itemmap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(itemmap.Width)) / 2), 0);
            itemmap.WindowState = FormWindowState.Normal;
            itemmap.StartPosition = FormStartPosition.CenterParent;
            itemmap.Show();
            itemmap.BringToFront();
        }

        private void RbtnServiceMaster_Click(object sender, EventArgs e)
        {
            FrmServiceMaster ServiceMaster = new FrmServiceMaster();
            splitContainer1.Panel2.Controls.Clear();
            ServiceMaster.TopLevel = false;
            ServiceMaster.Parent = this.splitContainer1.Panel2;
            ServiceMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ServiceMaster);
            ServiceMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ServiceMaster.Width)) / 2), 0);
            ServiceMaster.WindowState = FormWindowState.Normal;
            ServiceMaster.StartPosition = FormStartPosition.CenterParent;
            ServiceMaster.Show();
            ServiceMaster.BringToFront();
        }

        private void RbtnItemConversionMap_Click(object sender, EventArgs e)
        {

            FrmItemConversionMap ItemConversionMap = new FrmItemConversionMap();
            splitContainer1.Panel2.Controls.Clear();
            ItemConversionMap.TopLevel = false;
            ItemConversionMap.Parent = this.splitContainer1.Panel2;
            ItemConversionMap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemConversionMap);
            ItemConversionMap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemConversionMap.Width)) / 2), 0);
            ItemConversionMap.WindowState = FormWindowState.Normal;
            ItemConversionMap.StartPosition = FormStartPosition.CenterParent;
            ItemConversionMap.Show();
            ItemConversionMap.BringToFront();
        }

    

        private void rbnbtnSuppEnq_Click(object sender, EventArgs e)
        {
            FrmSupEnq SupEnq = new FrmSupEnq();
            splitContainer1.Panel2.Controls.Clear();
            SupEnq.TopLevel = false;
            SupEnq.Parent = this.splitContainer1.Panel2;
            SupEnq.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SupEnq);
            SupEnq.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SupEnq.Width)) / 2), 0);
            SupEnq.WindowState = FormWindowState.Normal;
            SupEnq.StartPosition = FormStartPosition.CenterParent;
            SupEnq.Show();
            SupEnq.BringToFront();
        }

        private void rbnbtnSuppQuot_Click(object sender, EventArgs e)
        {
            FrmSupQuot SupQuot = new FrmSupQuot();
            splitContainer1.Panel2.Controls.Clear();
            SupQuot.TopLevel = false;
            SupQuot.Parent = this.splitContainer1.Panel2;
            SupQuot.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SupQuot);
            SupQuot.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SupQuot.Width)) / 2), 0);
            SupQuot.WindowState = FormWindowState.Normal;
            SupQuot.StartPosition = FormStartPosition.CenterParent;
            SupQuot.Show();
            SupQuot.BringToFront();
        }

        private void RbnbtnSubConqutComp_Click(object sender, EventArgs e)
        {
            FrmSuppQuotCompar SuppQuotCompar = new FrmSuppQuotCompar();
            splitContainer1.Panel2.Controls.Clear();
            SuppQuotCompar.TopLevel = false;
            SuppQuotCompar.Parent = this.splitContainer1.Panel2;
            SuppQuotCompar.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SuppQuotCompar);
            SuppQuotCompar.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SuppQuotCompar.Width)) / 2), 0);
            SuppQuotCompar.WindowState = FormWindowState.Normal;
            SuppQuotCompar.StartPosition = FormStartPosition.CenterParent;
            SuppQuotCompar.Show();
            SuppQuotCompar.BringToFront();
        }

        private void RbnbtnPurchaseindent_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PurIndent.TopLevel = false;
            PurIndent.Parent = this.splitContainer1.Panel2;
            PurIndent.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurIndent);
            PurIndent.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurIndent.Width)) / 2), 0);
            PurIndent.WindowState = FormWindowState.Normal;
            PurIndent.StartPosition = FormStartPosition.CenterParent;
            PurIndent.Show();
            PurIndent.BringToFront();
        }

        private void RbtnPurIndentApproval_Click(object sender, EventArgs e)
        {
             FrmPurIndApp PurIndApp = new FrmPurIndApp();
            splitContainer1.Panel2.Controls.Clear();
            PurIndApp.TopLevel = false;
            PurIndApp.Parent = this.splitContainer1.Panel2;
            PurIndApp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurIndApp);
            PurIndApp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurIndApp.Width)) / 2), 0);
            PurIndApp.WindowState = FormWindowState.Normal;
            PurIndApp.StartPosition = FormStartPosition.CenterParent;
            PurIndApp.Show();
            PurIndApp.BringToFront();
        }
        

        
        private void RbnBtnServicePo_Click(object sender, EventArgs e)
        {
            FrmServicePo ServicePo = new FrmServicePo();
            splitContainer1.Panel2.Controls.Clear();
            ServicePo.TopLevel = false;
            ServicePo.Parent = this.splitContainer1.Panel2;
            ServicePo.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ServicePo);
            ServicePo.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ServicePo.Width)) / 2), 0);
            ServicePo.WindowState = FormWindowState.Normal;
            ServicePo.StartPosition = FormStartPosition.CenterParent;
            ServicePo.Show();
            ServicePo.BringToFront();
        }


        private void RbnbtnSubconposch_Click(object sender, EventArgs e)
        {
            FrmSubConPoSch SubConPoSch = new FrmSubConPoSch();
            splitContainer1.Panel2.Controls.Clear();
            SubConPoSch.TopLevel = false;
            SubConPoSch.Parent = this.splitContainer1.Panel2;
            SubConPoSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubConPoSch);
            SubConPoSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubConPoSch.Width)) / 2), 0);
            SubConPoSch.WindowState = FormWindowState.Normal;
            SubConPoSch.StartPosition = FormStartPosition.CenterParent;
            SubConPoSch.Show();
            SubConPoSch.BringToFront();
        }


        private void RbtnMRP_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MRP.TopLevel = false;
            MRP.Parent = this.splitContainer1.Panel2;
            MRP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MRP);
            MRP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MRP.Width)) / 2), 0);
            MRP.WindowState = FormWindowState.Normal;
            MRP.StartPosition = FormStartPosition.CenterParent;
            MRP.Show();
            MRP.BringToFront();
        }

        private void RtnSCSchAmd_Click(object sender, EventArgs e)
        {
            FrmSubConPoSchAmd SubConPoSchAmd = new FrmSubConPoSchAmd();
            splitContainer1.Panel2.Controls.Clear();
            SubConPoSchAmd.TopLevel = false;
            SubConPoSchAmd.Parent = this.splitContainer1.Panel2;
            SubConPoSchAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubConPoSchAmd);
            SubConPoSchAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubConPoSchAmd.Width)) / 2), 0);
            SubConPoSchAmd.WindowState = FormWindowState.Normal;
            SubConPoSchAmd.StartPosition = FormStartPosition.CenterParent;
            SubConPoSchAmd.Show();
            SubConPoSchAmd.BringToFront();
        }

        private void RbtnServicePoRpt_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("ServicePORpt", "Tbl_ServicePOHd", "Reports\\ServicePoTrans.rpt", "ServicePoNo", "Service Purchase Order No", "Reports\\ServicePoTrans.rpt", "ServicePoDate", "Purchase Order Date", 0, "ServicePoDate", 0, 0, 0, "", "", "", "", 0, "Service Purchase Order", 1, "Accyear");
            //Repnew.MdiParent = this;
            //Repnew.TopLevel = false;
            //Repnew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Repnew);
            //Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            //Repnew.WindowState = FormWindowState.Normal;
            //Repnew.Show();
            //Repnew.BringToFront();
            //Repnew.FormActivated();
        }

        private void RbtnSupPoPnd_Click(object sender, EventArgs e)
        {
            
        }

        private void RsbtnSupplierPo_Click(object sender, EventArgs e)
        {
        /////
           
        }

        private void RsbtnSupplierPoAmd_Click(object sender, EventArgs e)
        {
            
        }

        private void RsbtnSubcontractorPo_Click(object sender, EventArgs e)
        {
           
        }

        private void RsbtnSubcontractorPoAmd_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnSubPo_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnBtnPO_Click(object sender, EventArgs e)
        {

            FrmPOSupplier PoSupp = new FrmPOSupplier();
            splitContainer1.Panel2.Controls.Clear();
            PoSupp.TopLevel = false;
            PoSupp.Parent = this.splitContainer1.Panel2;
            PoSupp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PoSupp);
            PoSupp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PoSupp.Width)) / 2), 0);
            PoSupp.WindowState = FormWindowState.Normal;
            PoSupp.StartPosition = FormStartPosition.CenterParent;
            PoSupp.Show();
            PoSupp.BringToFront();

        }

        private void RbnBtnSuppoAmd_Click_1(object sender, EventArgs e)
        {
            FrmSuppPOAmd SuppPOAmd = new FrmSuppPOAmd();
            splitContainer1.Panel2.Controls.Clear();
            SuppPOAmd.TopLevel = false;
            SuppPOAmd.Parent = this.splitContainer1.Panel2;
            SuppPOAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SuppPOAmd);
            SuppPOAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SuppPOAmd.Width)) / 2), 0);
            SuppPOAmd.WindowState = FormWindowState.Normal;
            SuppPOAmd.StartPosition = FormStartPosition.CenterParent;
            SuppPOAmd.Show();
            SuppPOAmd.BringToFront();
        }

        private void RbtnPOschedule_Click(object sender, EventArgs e)
        {
            FrmSupSch SupSch = new FrmSupSch();
            splitContainer1.Panel2.Controls.Clear();
            SupSch.TopLevel = false;
            SupSch.Parent = this.splitContainer1.Panel2;
            SupSch.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SupSch);
            SupSch.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SupSch.Width)) / 2), 0);
            SupSch.WindowState = FormWindowState.Normal;
            SupSch.StartPosition = FormStartPosition.CenterParent;
            SupSch.Show();
            SupSch.BringToFront();
        }


        private void RbtnPOscheduleAmd_Click(object sender, EventArgs e)
        {
            FrmSupSchPOAmd SupSchPOAmd = new FrmSupSchPOAmd();
            splitContainer1.Panel2.Controls.Clear();
            SupSchPOAmd.TopLevel = false;
            SupSchPOAmd.Parent = this.splitContainer1.Panel2;
            SupSchPOAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SupSchPOAmd);
            SupSchPOAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SupSchPOAmd.Width)) / 2), 0);
            SupSchPOAmd.WindowState = FormWindowState.Normal;
            SupSchPOAmd.StartPosition = FormStartPosition.CenterParent;
            SupSchPOAmd.Show();
            SupSchPOAmd.BringToFront();
        }

        private void RsbtnSubconPo_Click(object sender, EventArgs e)
        {
            FrmSCPO SCPO = new FrmSCPO();
            splitContainer1.Panel2.Controls.Clear();
            SCPO.TopLevel = false;
            SCPO.Parent = this.splitContainer1.Panel2;
            SCPO.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCPO);
            SCPO.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCPO.Width)) / 2), 0);
            SCPO.WindowState = FormWindowState.Normal;
            SCPO.StartPosition = FormStartPosition.CenterParent;
            SCPO.Show();
            SCPO.BringToFront();
        }

        private void RsbtnSubconPoAmd_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCPOAmd.TopLevel = false;
            SCPOAmd.Parent = this.splitContainer1.Panel2;
            SCPOAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCPOAmd);
            SCPOAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCPOAmd.Width)) / 2), 0);
            SCPOAmd.WindowState = FormWindowState.Normal;
            SCPOAmd.StartPosition = FormStartPosition.CenterParent;
            SCPOAmd.Show();
            SCPOAmd.BringToFront();
        }

        private void RbtnComVsSupplier_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnPurIndent_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnGradeMaster_Click(object sender, EventArgs e)
        {
            FrmGrade Grade = new FrmGrade();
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

        private void RbtnStandard_Click(object sender, EventArgs e)
        {
            FrmStandard Standard = new FrmStandard();
            splitContainer1.Panel2.Controls.Clear();
            Standard.TopLevel = false;
            Standard.Parent = this.splitContainer1.Panel2;
            Standard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Standard);
            Standard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Standard.Width)) / 2), 0);
            Standard.WindowState = FormWindowState.Normal;
            Standard.StartPosition = FormStartPosition.CenterParent;
            Standard.Show();
            Standard.BringToFront();
        }

        private void RbtnSCPoApprove_Click(object sender, EventArgs e)
        {
            FrmSubContractorApproval SubPoApproval = new FrmSubContractorApproval();
            splitContainer1.Panel2.Controls.Clear();
            SubPoApproval.TopLevel = false;
            SubPoApproval.Parent = this.splitContainer1.Panel2;
            SubPoApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubPoApproval);
            SubPoApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubPoApproval.Width)) / 2), 0);
            SubPoApproval.WindowState = FormWindowState.Normal;
            SubPoApproval.StartPosition = FormStartPosition.CenterParent;
            SubPoApproval.Show();
            SubPoApproval.BringToFront();
        }

        private void RbtnSupplierApprove_Click(object sender, EventArgs e)
        {
            FrmPurchaseOrderApproval PoApproval = new FrmPurchaseOrderApproval();
            splitContainer1.Panel2.Controls.Clear();
            PoApproval.TopLevel = false;
            PoApproval.Parent = this.splitContainer1.Panel2;
            PoApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PoApproval);
            PoApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PoApproval.Width)) / 2), 0);
            PoApproval.WindowState = FormWindowState.Normal;
            PoApproval.StartPosition = FormStartPosition.CenterParent;
            PoApproval.Show();
            PoApproval.BringToFront();
          
        }

        private void RbtnWareHouse_DoubleClick(object sender, EventArgs e)
        {
            FrmPurchaseOrderApproval PoApproval = new FrmPurchaseOrderApproval();
            splitContainer1.Panel2.Controls.Clear();
            PoApproval.TopLevel = false;
            PoApproval.Parent = this.splitContainer1.Panel2;
            PoApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PoApproval);
            PoApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PoApproval.Width)) / 2), 0);
            PoApproval.WindowState = FormWindowState.Normal;
            PoApproval.StartPosition = FormStartPosition.CenterParent;
            PoApproval.Show();
            PoApproval.BringToFront();
        }

        private void RbtnWareHouse_Click(object sender, EventArgs e)
        {

            WorkCenter WareHouse = new WorkCenter();
            splitContainer1.Panel2.Controls.Clear();
            WareHouse.TopLevel = false;
            WareHouse.Parent = this.splitContainer1.Panel2;
            WareHouse.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WareHouse);
            WareHouse.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WareHouse.Width)) / 2), 0);
            WareHouse.WindowState = FormWindowState.Normal;
            WareHouse.StartPosition = FormStartPosition.CenterParent;
            WareHouse.Show();
            WareHouse.BringToFront();
        }

        private void RbtnWareHouseCat_Click(object sender, EventArgs e)
        {

            FrmWorkCenter WareHouseCat = new FrmWorkCenter();
            splitContainer1.Panel2.Controls.Clear();
            WareHouseCat.TopLevel = false;
            WareHouseCat.Parent = this.splitContainer1.Panel2;
            WareHouseCat.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WareHouseCat);
            WareHouseCat.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WareHouseCat.Width)) / 2), 0);
            WareHouseCat.WindowState = FormWindowState.Normal;
            WareHouseCat.StartPosition = FormStartPosition.CenterParent;
            WareHouseCat.Show();
            WareHouseCat.BringToFront();
        }

        private void RBtnMRPReports_Click(object sender, EventArgs e)
        {
            

        }

        private void RbtnRMMapping_Click(object sender, EventArgs e)
        {
            FrmRMMapping RMMAP = new FrmRMMapping();
            splitContainer1.Panel2.Controls.Clear();
            RMMAP.TopLevel = false;
            RMMAP.Parent = this.splitContainer1.Panel2;
            RMMAP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RMMAP);
            RMMAP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RMMAP.Width)) / 2), 0);
            RMMAP.WindowState = FormWindowState.Normal;
            RMMAP.StartPosition = FormStartPosition.CenterParent;
            RMMAP.Show();
            RMMAP.BringToFront();
        }

        private void RbtnPurRevRpt_Click(object sender, EventArgs e)
        {
            
        }

        private void BtnVendorReport_Click(object sender, EventArgs e)
        {
            FrmVendorReport VendorReport = new FrmVendorReport();
            splitContainer1.Panel2.Controls.Clear();
            VendorReport.TopLevel = false;
            VendorReport.Parent = this.splitContainer1.Panel2;
            VendorReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(VendorReport);
            VendorReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(VendorReport.Width)) / 2), 0);
            VendorReport.WindowState = FormWindowState.Normal;
            VendorReport.StartPosition = FormStartPosition.CenterParent;
            VendorReport.Show();
            VendorReport.BringToFront();
        }

        private void RbtMinMaxStock_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnbtnColor_Click(object sender, EventArgs e)
        {
            FrmColor Color = new FrmColor();
            splitContainer1.Panel2.Controls.Clear();
            Color.TopLevel = false;
            Color.Parent = this.splitContainer1.Panel2;
            Color.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Color);
            Color.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Color.Width)) / 2), 0);
            Color.WindowState = FormWindowState.Normal;
            Color.StartPosition = FormStartPosition.CenterParent;
            Color.Show();
            Color.BringToFront();
        }

        private void RbtnPrintBarCode_Click(object sender, EventArgs e)
        {
            PrintBarCode BarCode = new PrintBarCode();
            splitContainer1.Panel2.Controls.Clear();
            BarCode.TopLevel = false;
            BarCode.Parent = this.splitContainer1.Panel2;
            BarCode.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BarCode);
            BarCode.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BarCode.Width)) / 2), 0);
            BarCode.WindowState = FormWindowState.Normal;
            BarCode.StartPosition = FormStartPosition.CenterParent;
            BarCode.Show();
            BarCode.BringToFront();
        }

        private void RbtnPurchasebillvoucher_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PurchaseBillVoucher", "Tbl_PurchaseBillHd", "Reports\\PurchaseBillNew.rpt", "VoucherNo", "VoucherNo No", "Reports\\PurchaseBillNew.rpt", "VoucherDate", "", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Purchase Bill Voucher", 1, "");
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
        }

        private void RbtnSettingScreen_Click(object sender, EventArgs e)
        {
        }

        private void RbtnSettingScreen_Click_1(object sender, EventArgs e)
        {

            SettingScreenNew Setting = new SettingScreenNew();
            splitContainer1.Panel2.Controls.Clear();
            Setting.TopLevel = false;
            Setting.Parent = this.splitContainer1.Panel2;
            Setting.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Setting);
            Setting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Setting.Width)) / 2), 0);
            Setting.WindowState = FormWindowState.Normal;
            Setting.StartPosition = FormStartPosition.CenterParent;
            Setting.Show();
            Setting.BringToFront();
        }

        

        private void RBTNSUPSCH_Click(object sender, EventArgs e)
        {
           
        }

        private void RBTNSCSCH_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SubConSch", "Tbl_SubConPoSchHd", "Reports\\SubConSchedule.rpt", "ScheduleNo", "Schedule No", "Reports\\SubConSchedule.rpt", "ScheduleDate", "Schedule Date", 0, "", 0, 0, 0, "", "", "", "", 0, "SubCon Schedule", 1, "Accyear");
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

        private void RBTNSCSCH_Click_1(object sender, EventArgs e)
        {
           
        }

        private void RbnBtnPOGST_Click(object sender, EventArgs e)
        {
            FrmPOSupplierGST POSupplier = new FrmPOSupplierGST();
            splitContainer1.Panel2.Controls.Clear();
            POSupplier.TopLevel = false;
            POSupplier.Parent = this.splitContainer1.Panel2;
            POSupplier.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(POSupplier);
            POSupplier.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(POSupplier.Width)) / 2), 0);
            POSupplier.WindowState = FormWindowState.Normal;
            POSupplier.StartPosition = FormStartPosition.CenterParent;
            
            
            POSupplier.Show();
            POSupplier.BringToFront();
        }

        private void RbnBtnSuppoAmdGST_Click(object sender, EventArgs e)
        {
            FrmSuppPOAmdGST POSupplier = new FrmSuppPOAmdGST();
            splitContainer1.Panel2.Controls.Clear();
            POSupplier.TopLevel = false;
            POSupplier.Parent = this.splitContainer1.Panel2;
            POSupplier.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(POSupplier);
            POSupplier.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(POSupplier.Width)) / 2), 0);
            POSupplier.WindowState = FormWindowState.Normal;
            POSupplier.StartPosition = FormStartPosition.CenterParent;
            POSupplier.Show();
            POSupplier.BringToFront();
        }

        private void RsbtnSubconPoGST_Click(object sender, EventArgs e)
        {
            FrmSCPOGST scpogst = new FrmSCPOGST();
            splitContainer1.Panel2.Controls.Clear();
            scpogst.TopLevel = false;
            scpogst.Parent = this.splitContainer1.Panel2;
            scpogst.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(scpogst);
            scpogst.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(scpogst.Width)) / 2), 0);
            scpogst.WindowState = FormWindowState.Normal;
            scpogst.StartPosition = FormStartPosition.CenterParent;
            scpogst.Show();
            scpogst.BringToFront();

        }

        private void RsbtnSubconPoAmdGST_Click(object sender, EventArgs e)
        {

            FrmSCPOAmdGST scpoAgst = new FrmSCPOAmdGST();
            splitContainer1.Panel2.Controls.Clear();
            scpoAgst.TopLevel = false;
            scpoAgst.Parent = this.splitContainer1.Panel2;
            scpoAgst.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(scpoAgst);
            scpoAgst.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(scpoAgst.Width)) / 2), 0);
            scpoAgst.WindowState = FormWindowState.Normal;
            scpoAgst.StartPosition = FormStartPosition.CenterParent;
            scpoAgst.Show();
            scpoAgst.BringToFront();
        }

        private void RbtnServicePOGST_Click(object sender, EventArgs e)
        {
            
        }

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
            
        }

        private void ribbonButton2_Click(object sender, EventArgs e)
        {
            
        }

        private void ribbonButton3_Click(object sender, EventArgs e)
        {
            FrmElectricalItemsData ElectricalItemsData = new FrmElectricalItemsData();
            splitContainer1.Panel2.Controls.Clear();
            ElectricalItemsData.TopLevel = false;
            ElectricalItemsData.Parent = this.splitContainer1.Panel2;
            ElectricalItemsData.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ElectricalItemsData);
            ElectricalItemsData.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ElectricalItemsData.Width)) / 2), 0);
            ElectricalItemsData.WindowState = FormWindowState.Normal;
            ElectricalItemsData.StartPosition = FormStartPosition.CenterParent;
            ElectricalItemsData.Show();
            ElectricalItemsData.BringToFront();
        }

        private void RbtnMasterReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnUnApproved_Click(object sender, EventArgs e)
        {
            FrmUnApprovedVendorMapping PurchaseSummRpt = new FrmUnApprovedVendorMapping();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PurchaseSummRpt.TopLevel = false;
            PurchaseSummRpt.Parent = this.splitContainer1.Panel2;
            PurchaseSummRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchaseSummRpt);
            PurchaseSummRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchaseSummRpt.Width)) / 2), 0);
            PurchaseSummRpt.WindowState = FormWindowState.Normal;
            PurchaseSummRpt.Show();
            PurchaseSummRpt.BringToFront();
        }

        private void RbtnMainGroup_Click_1(object sender, EventArgs e)
        {
            FrmMainGroupMaster master = new FrmMainGroupMaster();
            splitContainer1.Panel2.Controls.Clear();
            master.TopLevel = false;
            master.Parent = this.splitContainer1.Panel2;
            master.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(master);
            master.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(master.Width)) / 2), 0);
            master.WindowState = FormWindowState.Normal;
            master.StartPosition = FormStartPosition.CenterParent;
            master.Show();
            master.BringToFront();
        }

        private void RbtnSubGroup_Click_1(object sender, EventArgs e)
        {
            FrmSubGroupMaster GroupDetails = new FrmSubGroupMaster();
            splitContainer1.Panel2.Controls.Clear();
            GroupDetails.TopLevel = false;
            GroupDetails.Parent = this.splitContainer1.Panel2;
            GroupDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GroupDetails);
            GroupDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GroupDetails.Width)) / 2), 0);
            GroupDetails.WindowState = FormWindowState.Normal;
            GroupDetails.StartPosition = FormStartPosition.CenterParent;
            GroupDetails.Show();
            GroupDetails.BringToFront();
        }

        private void RbtnItemMaster_Click_1(object sender, EventArgs e)
        {
            FrmItemDetails ItemMaster = new FrmItemDetails();
            splitContainer1.Panel2.Controls.Clear();
            ItemMaster.TopLevel = false;
            ItemMaster.Parent = this.splitContainer1.Panel2;
            ItemMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemMaster);
            ItemMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemMaster.Width)) / 2), 0);
            ItemMaster.WindowState = FormWindowState.Normal;
            ItemMaster.StartPosition = FormStartPosition.CenterParent;
            ItemMaster.Show();
            ItemMaster.BringToFront();
        }

        private void RbtnItemApproval_Click_1(object sender, EventArgs e)
        {
            FrmItemApproval ItemApproval = new FrmItemApproval();
            splitContainer1.Panel2.Controls.Clear();
            ItemApproval.TopLevel = false;
            ItemApproval.Parent = this.splitContainer1.Panel2;
            ItemApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemApproval);
            ItemApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemApproval.Width)) / 2), 0);
            ItemApproval.WindowState = FormWindowState.Normal;
            ItemApproval.StartPosition = FormStartPosition.CenterParent;
            ItemApproval.Show();
            ItemApproval.BringToFront();
        }

        private void RbtnVendorMaster_Click_1(object sender, EventArgs e)
        {
            FrmVendor Vendor = new FrmVendor();
            splitContainer1.Panel2.Controls.Clear();
            Vendor.TopLevel = false;
            Vendor.Parent = this.splitContainer1.Panel2;
            Vendor.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Vendor);
            Vendor.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Vendor.Width)) / 2), 0);
            Vendor.WindowState = FormWindowState.Normal;
            Vendor.StartPosition = FormStartPosition.CenterParent;
            Vendor.Show();
            Vendor.BringToFront();
        }

        private void RbtnVendorApproval_Click_1(object sender, EventArgs e)
        {
            FrmVendorApproval VendorApproval = new FrmVendorApproval();

            splitContainer1.Panel2.Controls.Clear();
            VendorApproval.TopLevel = false;
            VendorApproval.Parent = this.splitContainer1.Panel2;
            VendorApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(VendorApproval);
            VendorApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(VendorApproval.Width)) / 2), 0);
            VendorApproval.WindowState = FormWindowState.Normal;
            VendorApproval.StartPosition = FormStartPosition.CenterParent;
            VendorApproval.Show();
            VendorApproval.BringToFront();
        }

        private void RbtnVendorItemMapping_Click(object sender, EventArgs e)
        {
            FrmVendorItemMap itemmap = new FrmVendorItemMap();
            splitContainer1.Panel2.Controls.Clear();
            itemmap.TopLevel = false;
            itemmap.Parent = this.splitContainer1.Panel2;
            itemmap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(itemmap);
            itemmap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(itemmap.Width)) / 2), 0);
            itemmap.WindowState = FormWindowState.Normal;
            itemmap.StartPosition = FormStartPosition.CenterParent;
            itemmap.Show();
            itemmap.BringToFront();
        }

        private void RbtnPricePanelApproval_Click_1(object sender, EventArgs e)
        {
            PricepanelApproval PricePanel = new PricepanelApproval();
            splitContainer1.Panel2.Controls.Clear();
            PricePanel.TopLevel = false;
            PricePanel.Parent = this.splitContainer1.Panel2;
            PricePanel.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PricePanel);
            PricePanel.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PricePanel.Width)) / 2), 0);
            PricePanel.WindowState = FormWindowState.Normal;
            PricePanel.StartPosition = FormStartPosition.CenterParent;
            PricePanel.Show();
            PricePanel.BringToFront();
        }

        private void rbnbtnsubConOpeMaping_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SubconOprMap.TopLevel = false;
            SubconOprMap.Parent = this.splitContainer1.Panel2;
            SubconOprMap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubconOprMap);
            SubconOprMap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubconOprMap.Width)) / 2), 0);
            SubconOprMap.WindowState = FormWindowState.Normal;
            SubconOprMap.StartPosition = FormStartPosition.CenterParent;
            SubconOprMap.Show();
            SubconOprMap.BringToFront();
        }

        private void RbtnSubPricePanel_Click_1(object sender, EventArgs e)
        {
            FrmSubPricePanelApproval SubPricePanel = new FrmSubPricePanelApproval();
            splitContainer1.Panel2.Controls.Clear();
            SubPricePanel.TopLevel = false;
            SubPricePanel.Parent = this.splitContainer1.Panel2;
            SubPricePanel.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubPricePanel);
            SubPricePanel.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubPricePanel.Width)) / 2), 0);
            SubPricePanel.WindowState = FormWindowState.Normal;
            SubPricePanel.StartPosition = FormStartPosition.CenterParent;
            SubPricePanel.Show();
            SubPricePanel.BringToFront();
        }

        private void ribbonButton1_Click_1(object sender, EventArgs e)
        {
            FrmElectricItemCategory ElectricItemCategory = new FrmElectricItemCategory();
            splitContainer1.Panel2.Controls.Clear();
            ElectricItemCategory.TopLevel = false;
            ElectricItemCategory.Parent = this.splitContainer1.Panel2;
            ElectricItemCategory.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ElectricItemCategory);
            ElectricItemCategory.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ElectricItemCategory.Width)) / 2), 0);
            ElectricItemCategory.WindowState = FormWindowState.Normal;
            ElectricItemCategory.StartPosition = FormStartPosition.CenterParent;
            ElectricItemCategory.Show();
            ElectricItemCategory.BringToFront();
        }

        private void ribbonButton2_Click_1(object sender, EventArgs e)
        {
            FrmElectricalParameterType ElectricalParameterType = new FrmElectricalParameterType();
            splitContainer1.Panel2.Controls.Clear();
            ElectricalParameterType.TopLevel = false;
            ElectricalParameterType.Parent = this.splitContainer1.Panel2;
            ElectricalParameterType.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ElectricalParameterType);
            ElectricalParameterType.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ElectricalParameterType.Width)) / 2), 0);
            ElectricalParameterType.WindowState = FormWindowState.Normal;
            ElectricalParameterType.StartPosition = FormStartPosition.CenterParent;
            ElectricalParameterType.Show();
            ElectricalParameterType.BringToFront();
        }

        private void ElectricalItemsData_Click(object sender, EventArgs e)
        {
            FrmElectricalItemsData ElectricalItemsData = new FrmElectricalItemsData();
            splitContainer1.Panel2.Controls.Clear();
            ElectricalItemsData.TopLevel = false;
            ElectricalItemsData.Parent = this.splitContainer1.Panel2;
            ElectricalItemsData.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ElectricalItemsData);
            ElectricalItemsData.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ElectricalItemsData.Width)) / 2), 0);
            ElectricalItemsData.WindowState = FormWindowState.Normal;
            ElectricalItemsData.StartPosition = FormStartPosition.CenterParent;
            ElectricalItemsData.Show();
            ElectricalItemsData.BringToFront();
        }

        private void RbnServicePoRpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnProductTypeVsSubmapping_Click(object sender, EventArgs e)
        {
            FrmProdTypeVsSubconOprMap ProdTypeVsSubconOprMap = new FrmProdTypeVsSubconOprMap();
            splitContainer1.Panel2.Controls.Clear();
            ProdTypeVsSubconOprMap.TopLevel = false;
            ProdTypeVsSubconOprMap.Parent = this.splitContainer1.Panel2;
            ProdTypeVsSubconOprMap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProdTypeVsSubconOprMap);
            ProdTypeVsSubconOprMap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProdTypeVsSubconOprMap.Width)) / 2), 0);
            ProdTypeVsSubconOprMap.WindowState = FormWindowState.Normal;
            ProdTypeVsSubconOprMap.StartPosition = FormStartPosition.CenterParent;
            ProdTypeVsSubconOprMap.Show();
            ProdTypeVsSubconOprMap.BringToFront();
        }

        private void Rbtnprodtypescrpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnPurchaseRpt_Click(object sender, EventArgs e)
        {
            FrmPurchaseSummaryReport PurchaseSummRpt = new FrmPurchaseSummaryReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PurchaseSummRpt.TopLevel = false;
            PurchaseSummRpt.Parent = this.splitContainer1.Panel2;
            PurchaseSummRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchaseSummRpt);
            PurchaseSummRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchaseSummRpt.Width)) / 2), 0);
            PurchaseSummRpt.WindowState = FormWindowState.Normal;
            PurchaseSummRpt.Show();
            PurchaseSummRpt.BringToFront();
        }

        private void RbtnPurRevRpt_Click_1(object sender, EventArgs e)
        {
            FrmPurchaseRevRpt RevReport = new FrmPurchaseRevRpt();
            splitContainer1.Panel2.Controls.Clear();
            RevReport.TopLevel = false;
            RevReport.Parent = this.splitContainer1.Panel2;
            RevReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RevReport);
            RevReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RevReport.Width)) / 2), 0);
            RevReport.WindowState = FormWindowState.Normal;
            RevReport.StartPosition = FormStartPosition.CenterParent;
            RevReport.Show();
            RevReport.BringToFront();
        }

        private void RbtnPurIndent_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PurIndentRpt", "Tbl_PurIndentHd", "Reports\\PurIndentTran.rpt", "LocationCode", "Location Code", "Reports\\PurIndentTran.rpt", "", "", 0, "Indent_Dt", 0, 1, 0, "Indent_No", "Indent No", "", "", 0, "Purchase Indent", 1, "Accyr");
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
        }

       
        private void RsbtnSupplierPoAmd_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SupplierPOAmendment", "Tbl_POSupplierAmdHd", "Reports\\SuppPoAmend.rpt", "LocationCode", "Location Code", "Reports\\SuppPoAmend.rpt", "PoAmdDate", "Purchase Order Amendment Date", 0, "", 0, 1, 0, "PoAmdNo", "Purchase Order Amendment No", "", "", 0, "Purchase Order Amendment", 1, "Accyear");
            ReportAssign("SupplierPOAmendment", "Tbl_POSupplierAmdHd", "Reports\\SuppPoAmend.rpt", "LocationCode", "Location Code", "Reports\\SuppPoAmend.rpt", "PoAmdDate", "Purchase Order Amendment Date", 0, "", 0, 1, 0, "SupCode", "Supplier Code", "PoAmdNo", "Purchase order Amendment No", 0, "Supplier Purchase Order Amendment GST", 1, "Accyear");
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


        private void RsbtnSubcontractorPoAmd_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SCPOAMdRpt", "Tbl_SubConPoAmdHD", "Reports\\SCPoAmend.rpt", "LocationCode", "Location Code", "Reports\\SCPoAmend.rpt", "", "", 0, "SubConPoAmdDate", 0, 1, 0, "SubConPoAmdNo", "SC AMD No", "", "", 0, "Subcontractor Purchase Order Amendment", 1, "AccYear");          
            ReportAssign("SCPOAMdRpt", "Tbl_SubConPoAmdHD", "Reports\\SCPoAmend.rpt", "LocationCode", "Location Code", "Reports\\SCPoAmend.rpt", "", "", 0, "SubConPoAmdDate", 0, 1, 0, "SCCode", "Subcontractor Code", "SubConPoAmdNo", "Subcontractor Purchase order No", 0, "Subcontractor Purchase Order Amendment GST", 1, "Accyear");
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
        }

        private void RbtnServicePoRpt_Click_1(object sender, EventArgs e)
        {
            
        }

        private void RBTNSCSCH_Click_2(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SubConSch", "Tbl_SubConPoSchHd", "Reports\\SubConSchedule.rpt", "SubContractCode", "Vendor Code", "Reports\\SubConSchedule.rpt", "", "", 0, "ScheduleDate", 0, 1, 0, "ScheduleNo", "Schedule No", "", "", 0, "SubCon Schedule", 1, "Accyr");
            ReportAssign("SubConSch", "Tbl_SubConPoSchHd", "Reports\\SubConSchedule.rpt", "SubContractCode", "Vendor Code", "Reports\\SubConSchedule.rpt", "ScheduleDate", "Schedule Date", 0, "", 0, 1, 0, "SchMonth", "Schedule Month", "ScheduleNo", "Schedule No", 0, "Subcontractor Purchase Order Schedule", 1, "Accyr");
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

        private void RBTNSUPSCH_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SCPORpt", "Tbl_ScPoHd", "Reports\\SubConPo.rpt", "LocationCode", "Location Code", "Reports\\SubConPo.rpt", "", "", 0, "PoDt", 0, 1, 0, "PoNo", "PO No", "", "", 0, "Subcontractor Purchase Order", 1, "Accyr");
            ReportAssign("SupplierSch", "Tbl_SupplierScheduleHd", "Reports\\SuppPoSchedule.rpt", "SupplierCode", "Vendor Code", "Reports\\SuppPoSchedule.rpt", "", "", 0, "ScheduleDate", 0, 1, 0, "ScheduleMonth", "Schedule Month", "ScheduleNo", "Schedule No", 0, "Supplier Purchase Order Schedule", 1, "Accyear");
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

        private void RsbtnSubcontractorPo_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SCPORpt", "Tbl_ScPoHd", "Reports\\SubConPo.rpt", "LocationCode", "Location Code", "Reports\\SubConPo.rpt", "", "", 0, "PoDt", 0, 1, 0, "PoNo", "PO No", "", "", 0, "Subcontractor Purchase Order", 1, "Accyr");
            ReportAssign("SCPORpt", "Tbl_ScPoHd", "Reports\\SubConPo.rpt", "LocationCode", "Location Code", "Reports\\SubConPo.rpt", "", "", 0, "PODt", 0, 1, 0, "SCCode", "Subcontractor Code", "PONo", "Purchase order No", 0, "Subcontractor Purchase Order GST", 1, "Accyear");
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
        }

        private void RsbtnSupplierPo_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SupplierPO", "Tbl_POSupplierHd", "Reports\\SuppPoTrans.rpt", "LocationCode", "Location Code", "Reports\\SuppPoTrans.rpt", "PoDate", "Purchase Order Date", 0, "", 0, 1, 0, "PoNo", "Purchase order No", "", "", 0, "Purchase Order", 1, "Accyear");
            ReportAssign("SupplierPO", "Tbl_POSupplierHd", "Reports\\SuppPoTrans.rpt", "LocationCode", "Location Code", "Reports\\SuppPoTrans.rpt", "PoDate", "Purchase Order Date", 0, "", 0, 1, 0, "SupCode", "Supplier Code", "PoNo", "Purchase order No", 0, "Supplier Purchase Order GST", 1, "Accyear");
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

        private void RbnServicePoRpt_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ServicePORpt", "Tbl_ServicePOHd", "Reports\\ServicePoTrans.rpt", "LocationCode", "Location Code", "Reports\\ServicePoTrans.rpt", "ServicePoDate", "Purchase Order Date", 0, "ServicePoDate", 0, 1, 0, "ServicePoNo", "Service Purchase Order No", "", "", 0, "Service Purchase Order GST", 1, "Accyear");
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
        }

        private void RBtnMRPReports_Click_1(object sender, EventArgs e)
        {
            RawMaterialStdPlanningReport MRPReport = new RawMaterialStdPlanningReport();
            splitContainer1.Panel2.Controls.Clear();
            MRPReport.TopLevel = false;
            MRPReport.Parent = this.splitContainer1.Panel2;
            MRPReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MRPReport);
            MRPReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MRPReport.Width)) / 2), 0);
            MRPReport.WindowState = FormWindowState.Normal;
            MRPReport.StartPosition = FormStartPosition.CenterParent;
            MRPReport.Show();
            MRPReport.BringToFront();
        }

        private void Rbtnprodtypescrpt_Click_1(object sender, EventArgs e)
        {
            ProductTypeSCReport ProductTypeSCReport = new ProductTypeSCReport();
            splitContainer1.Panel2.Controls.Clear();
            ProductTypeSCReport.TopLevel = false;
            ProductTypeSCReport.Parent = this.splitContainer1.Panel2;
            ProductTypeSCReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductTypeSCReport);
            ProductTypeSCReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductTypeSCReport.Width)) / 2), 0);
            ProductTypeSCReport.WindowState = FormWindowState.Normal;
            ProductTypeSCReport.StartPosition = FormStartPosition.CenterParent;
            ProductTypeSCReport.Show();
            ProductTypeSCReport.BringToFront();
        }

        private void RbtMinMaxStock_Click_1(object sender, EventArgs e)
        {
            FrmMinStockAlertRpt MinStkRpt = new FrmMinStockAlertRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MinStkRpt.TopLevel = false;
            MinStkRpt.Parent = this.splitContainer1.Panel2;
            MinStkRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MinStkRpt);
            MinStkRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MinStkRpt.Width)) / 2), 0);
            MinStkRpt.WindowState = FormWindowState.Normal;
            MinStkRpt.Show();
            MinStkRpt.BringToFront();
        }

        private void RbtnSubPo_Click_1(object sender, EventArgs e)
        {
            FrmPoSummaryRpt PoSummaryRpt = new FrmPoSummaryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PoSummaryRpt.TopLevel = false;
            PoSummaryRpt.Parent = this.splitContainer1.Panel2;
            PoSummaryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PoSummaryRpt);
            PoSummaryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PoSummaryRpt.Width)) / 2), 0);
            PoSummaryRpt.WindowState = FormWindowState.Normal;
            PoSummaryRpt.StartPosition = FormStartPosition.CenterParent;
            PoSummaryRpt.Show();
            PoSummaryRpt.BringToFront();
        }

        private void RbtnSupPoPnd_Click_1(object sender, EventArgs e)
        {
            FrmPoVsGRNPendDetails POvsGrnpend = new FrmPoVsGRNPendDetails();
            splitContainer1.Panel2.Controls.Clear();
            POvsGrnpend.TopLevel = false;
            POvsGrnpend.Parent = this.splitContainer1.Panel2;
            POvsGrnpend.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(POvsGrnpend);
            POvsGrnpend.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(POvsGrnpend.Width)) / 2), 0);
            POvsGrnpend.WindowState = FormWindowState.Normal;
            POvsGrnpend.StartPosition = FormStartPosition.CenterParent;
            POvsGrnpend.Show();
            POvsGrnpend.BringToFront();
        }

        private void RbtnMaterialPlanning_Click(object sender, EventArgs e)
        {
            FrmMaterialPlanning MatPlanning = new FrmMaterialPlanning();
            splitContainer1.Panel2.Controls.Clear();
            MatPlanning.TopLevel = false;
            MatPlanning.Parent = this.splitContainer1.Panel2;
            MatPlanning.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatPlanning);
            MatPlanning.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatPlanning.Width)) / 2), 0);
            MatPlanning.WindowState = FormWindowState.Normal;
            MatPlanning.StartPosition = FormStartPosition.CenterParent;
            MatPlanning.Show();
            MatPlanning.BringToFront();
        }

        private void CustomRpt_Click(object sender, EventArgs e)
        {
            FrmPurchaseCutomizeReportMDI InvoiceAverage = new FrmPurchaseCutomizeReportMDI();
            InvoiceAverage.WindowState = FormWindowState.Maximized;
            InvoiceAverage.Show();
            InvoiceAverage.BringToFront();
           
        }

        private void RbtnIndent_Click(object sender, EventArgs e)
        {
            IndentVsPORpt IndentPORpt = new IndentVsPORpt();
            splitContainer1.Panel2.Controls.Clear();
            IndentPORpt.TopLevel = false;
            IndentPORpt.Parent = this.splitContainer1.Panel2;
            IndentPORpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IndentPORpt);
            IndentPORpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IndentPORpt.Width)) / 2), 0);
            IndentPORpt.WindowState = FormWindowState.Normal;
            IndentPORpt.StartPosition = FormStartPosition.CenterParent;
            IndentPORpt.Show();
            IndentPORpt.BringToFront();
        }

        private void RbtnTermscondition_Click(object sender, EventArgs e)
        {
            FrmTermsCondition FrmTermsCondition = new FrmTermsCondition();
            splitContainer1.Panel2.Controls.Clear();
            FrmTermsCondition.TopLevel = false;
            FrmTermsCondition.Parent = this.splitContainer1.Panel2;
            FrmTermsCondition.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmTermsCondition);
            FrmTermsCondition.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmTermsCondition.Width)) / 2), 0);
            FrmTermsCondition.WindowState = FormWindowState.Normal;
            FrmTermsCondition.StartPosition = FormStartPosition.CenterParent;
            FrmTermsCondition.Show();
            FrmTermsCondition.BringToFront();
        }

        private void Rbn_ScheduleApproval_Click(object sender, EventArgs e)
        {
            
        }

      

        private void RbnSubConApproval_Click(object sender, EventArgs e)
        {
            MdlAuto.Approval = 2;
            FrmScheduleApproval ScheduleApproval = new FrmScheduleApproval();
            splitContainer1.Panel2.Controls.Clear();
            ScheduleApproval.TopLevel = false;
            ScheduleApproval.Parent = this.splitContainer1.Panel2;
            ScheduleApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScheduleApproval);
            ScheduleApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScheduleApproval.Width)) / 2), 0);
            ScheduleApproval.WindowState = FormWindowState.Normal;
            ScheduleApproval.StartPosition = FormStartPosition.CenterParent;
            ScheduleApproval.Show();
            ScheduleApproval.BringToFront();
        }

        private void RbnPOScheduleApproval_Click(object sender, EventArgs e)
        {
            MdlAuto.Approval = 1;
            FrmScheduleApproval ScheduleApproval = new FrmScheduleApproval();
            splitContainer1.Panel2.Controls.Clear();
            ScheduleApproval.TopLevel = false;
            ScheduleApproval.Parent = this.splitContainer1.Panel2;
            ScheduleApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScheduleApproval);
            ScheduleApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScheduleApproval.Width)) / 2), 0);
            ScheduleApproval.WindowState = FormWindowState.Normal;
            ScheduleApproval.StartPosition = FormStartPosition.CenterParent;
            ScheduleApproval.Show();
            ScheduleApproval.BringToFront();
        }

        private void RbtnItemTemplate_Click(object sender, EventArgs e)
        {
            FrmItemMasterTemp FrmTermsCondition = new FrmItemMasterTemp();
            splitContainer1.Panel2.Controls.Clear();
            FrmTermsCondition.TopLevel = false;
            FrmTermsCondition.Parent = this.splitContainer1.Panel2;
            FrmTermsCondition.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmTermsCondition);
            FrmTermsCondition.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmTermsCondition.Width)) / 2), 0);
            FrmTermsCondition.WindowState = FormWindowState.Normal;
            FrmTermsCondition.StartPosition = FormStartPosition.CenterParent;
            FrmTermsCondition.Show();
            FrmTermsCondition.BringToFront();
        }

        private void RbtngenBom_Click(object sender, EventArgs e)
        {
            FrmGenerateBom FrmTermsCondition = new FrmGenerateBom();
            splitContainer1.Panel2.Controls.Clear();
            FrmTermsCondition.TopLevel = false;
            FrmTermsCondition.Parent = this.splitContainer1.Panel2;
            FrmTermsCondition.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmTermsCondition);
            FrmTermsCondition.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmTermsCondition.Width)) / 2), 0);
            FrmTermsCondition.WindowState = FormWindowState.Normal;
            FrmTermsCondition.StartPosition = FormStartPosition.CenterParent;
            FrmTermsCondition.Show();
            FrmTermsCondition.BringToFront();
        }

        private void RbtnGroupMaster_Click(object sender, EventArgs e)
        {

        }

        private void rbtnItemMasterTemp_Click(object sender, EventArgs e)
        {
            ItemMasterTemplate FrmTermsCondition = new ItemMasterTemplate();
            splitContainer1.Panel2.Controls.Clear();
            FrmTermsCondition.TopLevel = false;
            FrmTermsCondition.Parent = this.splitContainer1.Panel2;
            FrmTermsCondition.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmTermsCondition);
            FrmTermsCondition.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmTermsCondition.Width)) / 2), 0);
            FrmTermsCondition.WindowState = FormWindowState.Normal;
            FrmTermsCondition.StartPosition = FormStartPosition.CenterParent;
            FrmTermsCondition.Show();
            FrmTermsCondition.BringToFront();
        }

        private void Rbtnpurchasepending_Click(object sender, EventArgs e)
        {

            FrmPurchasePending PurchasePending = new FrmPurchasePending();
            splitContainer1.Panel2.Controls.Clear();
            PurchasePending.TopLevel = false;
            PurchasePending.Parent = this.splitContainer1.Panel2;
            PurchasePending.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchasePending);
            PurchasePending.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchasePending.Width)) / 2), 0);
            PurchasePending.WindowState = FormWindowState.Normal;
            PurchasePending.StartPosition = FormStartPosition.CenterParent;
            PurchasePending.Show();
            PurchasePending.BringToFront();
        }

        private void RbtnServicePOGST_Click_1(object sender, EventArgs e)
        {
            FrmServicePoGST SPOGST = new FrmServicePoGST();
            splitContainer1.Panel2.Controls.Clear();
            SPOGST.TopLevel = false;
            SPOGST.Parent = this.splitContainer1.Panel2;
            SPOGST.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SPOGST);
            SPOGST.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SPOGST.Width)) / 2), 0);
            SPOGST.WindowState = FormWindowState.Normal;
            SPOGST.StartPosition = FormStartPosition.CenterParent;
            SPOGST.Show();
            SPOGST.BringToFront();
        }

        private void RbtnSerPoAmd_Click(object sender, EventArgs e)
        {
            FrmServicePoAmendmentGST SerPoAmd = new FrmServicePoAmendmentGST();
            splitContainer1.Panel2.Controls.Clear();
            SerPoAmd.TopLevel = false;
            SerPoAmd.Parent = this.splitContainer1.Panel2;
            SerPoAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SerPoAmd);
            SerPoAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SerPoAmd.Width)) / 2), 0);
            SerPoAmd.WindowState = FormWindowState.Normal;
            SerPoAmd.StartPosition = FormStartPosition.CenterParent;
            SerPoAmd.Show();
            SerPoAmd.BringToFront();
        }

        private void Rbn_SupSchAmd_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SCPORpt", "Tbl_ScPoHd", "Reports\\SubConPo.rpt", "LocationCode", "Location Code", "Reports\\SubConPo.rpt", "", "", 0, "PoDt", 0, 1, 0, "PoNo", "PO No", "", "", 0, "Subcontractor Purchase Order", 1, "Accyr");
            ReportAssign("SupplierSchAmd", "Tbl_SupSchAmdHd", "Reports\\SuppPoScheduleAmd.rpt", "SuppCode", "Vendor Code", "Reports\\SuppPoScheduleAmd.rpt", "", "", 0, "SchAmdDt", 0, 1, 0, "SchAmdNo", "Schedule No", "", "", 0, "Supplier Purchase Order Schedule Amendment", 1, "Accyear");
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

        private void RbtnCashExp_Click(object sender, EventArgs e)
        {
            FrmCashExpenses SerPoAmd = new FrmCashExpenses();
            splitContainer1.Panel2.Controls.Clear();
            SerPoAmd.TopLevel = false;
            SerPoAmd.Parent = this.splitContainer1.Panel2;
            SerPoAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SerPoAmd);
            SerPoAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SerPoAmd.Width)) / 2), 0);
            SerPoAmd.WindowState = FormWindowState.Normal;
            SerPoAmd.StartPosition = FormStartPosition.CenterParent;
            SerPoAmd.Show();
            SerPoAmd.BringToFront();
        }

       

        private void RbtnCashExpenses_Click(object sender, EventArgs e)
        {

            FrmCashExpenses SerPoAmd = new FrmCashExpenses();
            splitContainer1.Panel2.Controls.Clear();
            SerPoAmd.TopLevel = false;
            SerPoAmd.Parent = this.splitContainer1.Panel2;
            SerPoAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SerPoAmd);
            SerPoAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SerPoAmd.Width)) / 2), 0);
            SerPoAmd.WindowState = FormWindowState.Normal;
            SerPoAmd.StartPosition = FormStartPosition.CenterParent;
            SerPoAmd.Show();
            SerPoAmd.BringToFront();
        }

        private void RbtnPurindBud_Click(object sender, EventArgs e)
        {

            FrmPurIndentBudget PurIndentBudget = new FrmPurIndentBudget();
            splitContainer1.Panel2.Controls.Clear();
            PurIndentBudget.TopLevel = false;
            PurIndentBudget.Parent = this.splitContainer1.Panel2;
            PurIndentBudget.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurIndentBudget);
            PurIndentBudget.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurIndentBudget.Width)) / 2), 0);
            PurIndentBudget.WindowState = FormWindowState.Normal;
            PurIndentBudget.StartPosition = FormStartPosition.CenterParent;
            PurIndentBudget.Show();
            PurIndentBudget.BringToFront();
        }

        private void RbtnGenerateBom_Click(object sender, EventArgs e)
        {
            FrmGenerateBom FrmTermsCondition = new FrmGenerateBom();
            splitContainer1.Panel2.Controls.Clear();
            FrmTermsCondition.TopLevel = false;
            FrmTermsCondition.Parent = this.splitContainer1.Panel2;
            FrmTermsCondition.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmTermsCondition);
            FrmTermsCondition.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmTermsCondition.Width)) / 2), 0);
            FrmTermsCondition.WindowState = FormWindowState.Normal;
            FrmTermsCondition.StartPosition = FormStartPosition.CenterParent;
            FrmTermsCondition.Show();
            FrmTermsCondition.BringToFront();
        }

        private void RbtnCashReport_Click(object sender, EventArgs e)
        {

            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("CashExpenseNO", "Tbl_CashExpenseHd", "Reports\\LEAVREQ.rpt", "CashExpenseNO", "CashExpenseNO", "Reports\\LEAVREQ.rpt", "CashExpDate", "", 0, "CashExpenseNO", 0, 0, 0, "", "", "", "", 0, "Cash Expensions Report", 1, "");
            //Repnew.MdiParent = this;
            //Repnew.TopLevel = false;
            //Repnew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Repnew);
            //Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            //Repnew.WindowState = FormWindowState.Normal;
            //Repnew.Show();
            //Repnew.BringToFront();
            //Repnew.FormActivated();

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CashExpenseNO", "Tbl_CashExpenseHd", "Reports\\LEAVREQ.rpt", "CashExpNo", "CashExpenseNO", "Reports\\LEAVREQ.rpt", "CashExpDate", "CashExpDate", 0, "", 0, 0, 0, "", "", "", "", 0, "Cash Expenses", 1, "Accyear");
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

        private void Rbtnothers_Click(object sender, EventArgs e)
        {

        }

        private void RbtnSummaryReport_Click(object sender, EventArgs e)
        {

        }

        private void ribbonButton1_Click_2(object sender, EventArgs e)
        {
            FrmBudgetReport BudgetReport = new FrmBudgetReport();
            splitContainer1.Panel2.Controls.Clear();
            BudgetReport.TopLevel = false;
            BudgetReport.Parent = this.splitContainer1.Panel2;
            BudgetReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BudgetReport);
            BudgetReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BudgetReport.Width)) / 2), 0);
            BudgetReport.WindowState = FormWindowState.Normal;
            BudgetReport.StartPosition = FormStartPosition.CenterParent;
            BudgetReport.Show();
            BudgetReport.BringToFront();
     }

        private void Rbn_PurIndentVsPoreport_Click(object sender, EventArgs e)
        {
            FrmPurIndentVsPoReport PurIndentVsPoReport = new FrmPurIndentVsPoReport();
            splitContainer1.Panel2.Controls.Clear();
            PurIndentVsPoReport.TopLevel = false;
            PurIndentVsPoReport.Parent = this.splitContainer1.Panel2;
            PurIndentVsPoReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurIndentVsPoReport);
            PurIndentVsPoReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurIndentVsPoReport.Width)) / 2), 0);
            PurIndentVsPoReport.WindowState = FormWindowState.Normal;
            PurIndentVsPoReport.StartPosition = FormStartPosition.CenterParent;
            PurIndentVsPoReport.Show();
            PurIndentVsPoReport.BringToFront();
        }

        private void RbtnComVsSupplier_Click_1(object sender, EventArgs e)
        {
            FrmComponentVsSupplier ComVsSupp = new FrmComponentVsSupplier();
            splitContainer1.Panel2.Controls.Clear();
            ComVsSupp.TopLevel = false;
            ComVsSupp.Parent = this.splitContainer1.Panel2;
            ComVsSupp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ComVsSupp);
            ComVsSupp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ComVsSupp.Width)) / 2), 0);
            ComVsSupp.WindowState = FormWindowState.Normal;
            ComVsSupp.StartPosition = FormStartPosition.CenterParent;
            ComVsSupp.Show();
            ComVsSupp.BringToFront();
        }

        private void RbtnScSchAmd_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SubConSchAmd", "ViwSubConCrystal", "Reports\\SubConScheduleAmd.rpt", "LocationCode", "Location Code", "Reports\\SubConScheduleAmd.rpt", "ScheduleDate", "Schedule Date", 0, "", 0, 1, 0, "SubContractCode", "Party Code", "SubConPoSchAmdNo", "ScheduleAmd No", 0, "Subcontractor Purchase Order Schedule Amendment", 1, "AccYear");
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

        private void RbtnScheduleSummaryReport_Click(object sender, EventArgs e)
        {
            FrmScheduleSummaryReport ComVsSupp = new FrmScheduleSummaryReport();
            splitContainer1.Panel2.Controls.Clear();
            ComVsSupp.TopLevel = false;
            ComVsSupp.Parent = this.splitContainer1.Panel2;
            ComVsSupp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ComVsSupp);
            ComVsSupp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ComVsSupp.Width)) / 2), 0);
            ComVsSupp.WindowState = FormWindowState.Normal;
            ComVsSupp.StartPosition = FormStartPosition.CenterParent;
            ComVsSupp.Show();
            ComVsSupp.BringToFront();
        }

        private void RbtnSupplierScheduleAmd_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ScheduleAmd", "Tbl_SupSchAmdHd", "Reports\\SuppPoScheduleAmd.rpt", "SchAmdNo", "SchAmdNo", "Reports\\SuppPoScheduleAmd.rpt", "SchAmdDt", "", 0, "SchAmdNo", 0, 0, 0, "", "", "", "", 0, "Supplier Purchase Order Schedule Amendment", 1, "");
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
        }

        private void Rbtn_Model_Click(object sender, EventArgs e)
        {
            frmModel Model = new frmModel();
            splitContainer1.Panel2.Controls.Clear();
            Model.TopLevel = false;
            Model.Parent = this.splitContainer1.Panel2;
            Model.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Model);
            Model.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Model.Width)) / 2), 0);
            Model.WindowState = FormWindowState.Normal;
            Model.StartPosition = FormStartPosition.CenterParent;
            Model.Show();
            Model.BringToFront();
        }

        private void rbuttonservicepoamd_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("ServiceAmdqty", "Tbl_ServicePOAmdHd", "Reports\\Servicepoamd.rpt", "AmendServicePoNo", "AmendmentServicePoNo", "Reports\\Servicepoamd.rpt", "AmendServicePoDate", "AmendmentServicePoDate", 0, "", 0, 0, 0, "", "", "", "", 0, "Service PO Amendment Report", 1, "Accyear");
            //Report.MdiParent = this;
            //Report.TopLevel = false;
            //Report.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Report);
            //Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            //Report.WindowState = FormWindowState.Normal;
            //Report.Show();
            //Report.BringToFront();
            //Report.FormActivated();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ServiceAmdqty", "Tbl_ServicePOAmdHd", "Reports\\Servicepoamd.rpt", "LocationCode", "Location Code", "Reports\\Servicepoamd.rpt", "AmendServicePoDate", "Service PO Amendment Date", 0, "AmendServicePoDate", 0, 1, 0, "AmendServicePoNo", "Service PO Amendment", "", "", 0, "Service Purchase Order Amendment GST", 1, "Accyear");
            Repnew.MdiParent = this;
            Repnew.TopLevel = false;
            Repnew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Repnew);
            Repnew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Repnew.Width)) / 2), 0);
            Repnew.WindowState = FormWindowState.Normal;
            Repnew.Show();
            Repnew.BringToFront();
            Repnew.FormActivated();
        }

        private void RbtnServicepo_Click(object sender, EventArgs e)
        {

        }

        private void splitContainer1_Panel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void rbtn_MaterialCategoryMaster_Click(object sender, EventArgs e)
        {
            MaterialCategoryMaster MaterialCategoryMaster = new MaterialCategoryMaster();
            splitContainer1.Panel2.Controls.Clear();
            MaterialCategoryMaster.TopLevel = false;
            MaterialCategoryMaster.Parent = this.splitContainer1.Panel2;
            MaterialCategoryMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaterialCategoryMaster);
            MaterialCategoryMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaterialCategoryMaster.Width)) / 2), 0);
            MaterialCategoryMaster.WindowState = FormWindowState.Normal;
            MaterialCategoryMaster.StartPosition = FormStartPosition.CenterParent;
            MaterialCategoryMaster.Show();
            MaterialCategoryMaster.BringToFront();
        }

        private void RbnPurchase_RibbonEvent(object sender, C1.Win.C1Ribbon.RibbonEventArgs e)
        {

        }

        private void RbtnMaterialMapping_Click(object sender, EventArgs e)
        {

            MaterialMapping Mapping = new MaterialMapping();
            splitContainer1.Panel2.Controls.Clear();
            Mapping.TopLevel = false;
            Mapping.Parent = this.splitContainer1.Panel2;
            Mapping.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Mapping);
            Mapping.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Mapping.Width)) / 2), 0);
            Mapping.WindowState = FormWindowState.Normal;
            Mapping.StartPosition = FormStartPosition.CenterParent;
            Mapping.Show();
            Mapping.BringToFront();
        }

        private void RbtnPurchaseIndentMRP_Click(object sender, EventArgs e)
        {
            MaterialRequirementsPlanning Mapping = new MaterialRequirementsPlanning();
            splitContainer1.Panel2.Controls.Clear();
            Mapping.TopLevel = false;
            Mapping.Parent = this.splitContainer1.Panel2;
            Mapping.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Mapping);
            Mapping.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Mapping.Width)) / 2), 0);
            Mapping.WindowState = FormWindowState.Normal;
            Mapping.StartPosition = FormStartPosition.CenterParent;
            Mapping.Show();
            Mapping.BringToFront();
        }

       
        
                                         
       
        
    }
}
