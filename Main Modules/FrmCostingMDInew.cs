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
    public partial class FrmCostingMDInew : Form
    {
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
    

        FrmRepNew Repnew = new FrmRepNew();
        FrmReport Report = new FrmReport();
        
      
        public FrmCostingMDInew()
        {
            InitializeComponent();
            SW.Readinifile();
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
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnParty")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnParty);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnProduct")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnProduct);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnCostStandard")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnCostStandard);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnMaterial")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnMaterial);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnProcesses")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnProcesses);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnMatGapAnal")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnMatGapAnal);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnAccounts")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnAccounts);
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
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "","Costing","");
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

                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnParty")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnParty, Dt);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnProduct")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnProduct, Dt);
                        }
                      
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnCostStandard")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnCostStandard, Dt);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnMaterial")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMaterial, Dt);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnProcesses")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnProcesses, Dt);
                        }
                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnMatGapAnal")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnMatGapAnal, Dt);
                        }

                        if (RbnPurchase.Tabs[i].Groups[0].Items[j].Name == "RbtnAccounts")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnAccounts, Dt);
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

        }

        private void RbnMaterialCategory_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBOMNew_Click(object sender, EventArgs e)
        {
           
        }

        private void RBnCompetitor_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnGeneralStd_Click(object sender, EventArgs e)
        {
          
        }

        private void RbnMaterialMaster_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnRawMaterial_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnProductPrice_Click(object sender, EventArgs e)
        {
           
        }

        private void RBtnBillOfProcess_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnVendor_Click(object sender, EventArgs e)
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

      

        private void RbtnCustGroup_Click(object sender, EventArgs e)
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

        private void RbtnProdFamily_Click(object sender, EventArgs e)
        {
            FrmProductFamilyMaster ProductFamily = new FrmProductFamilyMaster();
            splitContainer1.Panel2.Controls.Clear();
            ProductFamily.TopLevel = false;
            ProductFamily.Parent = this.splitContainer1.Panel2;
            ProductFamily.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductFamily);
            ProductFamily.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductFamily.Width)) / 2), 0);
            ProductFamily.WindowState = FormWindowState.Normal;
            ProductFamily.StartPosition = FormStartPosition.CenterParent;
            ProductFamily.Show();
            ProductFamily.BringToFront();
        }

     

        private void RbtnProductPrice_Click(object sender, EventArgs e)
        {
            ProductPrice ProductPrice = new ProductPrice();
            splitContainer1.Panel2.Controls.Clear();
            ProductPrice.TopLevel = false;
            ProductPrice.Parent = this.splitContainer1.Panel2;
            ProductPrice.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductPrice);
            ProductPrice.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductPrice.Width)) / 2), 0);
            ProductPrice.WindowState = FormWindowState.Normal;
            ProductPrice.StartPosition = FormStartPosition.CenterParent;
            ProductPrice.Show();
            ProductPrice.BringToFront();
        }

        private void RbtnCompetitorPrice_Click(object sender, EventArgs e)
        {
            Competitor_Price_Details Competitor = new Competitor_Price_Details();
            splitContainer1.Panel2.Controls.Clear();
            Competitor.TopLevel = false;
            Competitor.Parent = this.splitContainer1.Panel2;
            Competitor.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Competitor);
            Competitor.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Competitor.Width)) / 2), 0);
            Competitor.WindowState = FormWindowState.Normal;
            Competitor.StartPosition = FormStartPosition.CenterParent;
            Competitor.Show();
            Competitor.BringToFront();
        }

        private void RbtnBOM_Click(object sender, EventArgs e)
        {
            FrmBomNew BomNew = new FrmBomNew();
            splitContainer1.Panel2.Controls.Clear();
            BomNew.TopLevel = false;
            BomNew.Parent = this.splitContainer1.Panel2;
            BomNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BomNew);
            BomNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BomNew.Width)) / 2), 0);
            BomNew.WindowState = FormWindowState.Normal;
            BomNew.StartPosition = FormStartPosition.CenterParent;
            BomNew.Show();
            BomNew.BringToFront();
        }

        private void RbtnUom_Click(object sender, EventArgs e)
        {
            FrmUOM UOM = new FrmUOM();
            ControlsMin();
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

        private void RbtnMatSpec_Click(object sender, EventArgs e)
        {
            frmMatSpec MatSpec = new frmMatSpec();
            splitContainer1.Panel2.Controls.Clear();
            MatSpec.TopLevel = false;
            MatSpec.Parent = this.splitContainer1.Panel2;
            MatSpec.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatSpec);
            MatSpec.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatSpec.Width)) / 2), 0);
            MatSpec.WindowState = FormWindowState.Normal;
            MatSpec.StartPosition = FormStartPosition.CenterParent;
            MatSpec.Show();
            MatSpec.BringToFront();
        }

        private void RbtnMaterialmas_Click(object sender, EventArgs e)
        {

            frmMatMast MatMast = new frmMatMast();
            splitContainer1.Panel2.Controls.Clear();
            MatMast.TopLevel = false;
            MatMast.Parent = this.splitContainer1.Panel2;
            MatMast.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatMast);
            MatMast.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatMast.Width)) / 2), 0);
            MatMast.WindowState = FormWindowState.Normal;
            MatMast.StartPosition = FormStartPosition.CenterParent;
            MatMast.Show();
            MatMast.BringToFront();
        }

        private void RbtnMaterialCat_Click(object sender, EventArgs e)
        {
            FrmMaterialCategory MaterialCategory = new FrmMaterialCategory();
            splitContainer1.Panel2.Controls.Clear();
            MaterialCategory.TopLevel = false;
            MaterialCategory.Parent = this.splitContainer1.Panel2;
            MaterialCategory.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaterialCategory);
            MaterialCategory.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaterialCategory.Width)) / 2), 0);
            MaterialCategory.WindowState = FormWindowState.Normal;
            MaterialCategory.StartPosition = FormStartPosition.CenterParent;
            MaterialCategory.Show();
            MaterialCategory.BringToFront();
        }

        private void RbtnGenStd_Click(object sender, EventArgs e)
        {
            FrmGeneralStandard GeneralStandard = new FrmGeneralStandard();
            splitContainer1.Panel2.Controls.Clear();
            GeneralStandard.TopLevel = false;
            GeneralStandard.Parent = this.splitContainer1.Panel2;
            GeneralStandard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GeneralStandard);
            GeneralStandard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GeneralStandard.Width)) / 2), 0);
            GeneralStandard.WindowState = FormWindowState.Normal;
            GeneralStandard.StartPosition = FormStartPosition.CenterParent;
            GeneralStandard.Show();
            GeneralStandard.BringToFront();
        }

        private void RbtnRawMatStd_Click(object sender, EventArgs e)
        {

            frmRawMatStds RawMatStds = new frmRawMatStds();
            splitContainer1.Panel2.Controls.Clear();
            RawMatStds.TopLevel = false;
            RawMatStds.Parent = this.splitContainer1.Panel2;
            RawMatStds.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RawMatStds);
            RawMatStds.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RawMatStds.Width)) / 2), 0);
            RawMatStds.WindowState = FormWindowState.Normal;
            RawMatStds.StartPosition = FormStartPosition.CenterParent;
            RawMatStds.Show();
            RawMatStds.BringToFront();
        }

        private void RbtnBillprocess_Click(object sender, EventArgs e)
        {
            BillOfProcess BillOfProcess = new BillOfProcess();
            splitContainer1.Panel2.Controls.Clear();
            BillOfProcess.TopLevel = false;
            BillOfProcess.Parent = this.splitContainer1.Panel2;
            BillOfProcess.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BillOfProcess);
            BillOfProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BillOfProcess.Width)) / 2), 0);
            BillOfProcess.WindowState = FormWindowState.Normal;
            BillOfProcess.StartPosition = FormStartPosition.CenterParent;
            BillOfProcess.Show();
            BillOfProcess.BringToFront();
        }

        private void RbtnOperation_Click(object sender, EventArgs e)
        {

            FrmOperation Operation = new FrmOperation();
            splitContainer1.Panel2.Controls.Clear();
            Operation.TopLevel = false;
            Operation.Parent = this.splitContainer1.Panel2;
            Operation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Operation);
            Operation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Operation.Width)) / 2), 0);
            Operation.WindowState = FormWindowState.Normal;
            Operation.StartPosition = FormStartPosition.CenterParent;
            Operation.Show();
            Operation.BringToFront();

        }

        private void RbtnWorkCenter_Click(object sender, EventArgs e)
        {
            WorkCenter WorkCenter = new WorkCenter();
            splitContainer1.Panel2.Controls.Clear();
            WorkCenter.TopLevel = false;
            WorkCenter.Parent = this.splitContainer1.Panel2;
            WorkCenter.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkCenter);
            WorkCenter.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkCenter.Width)) / 2), 0);
            WorkCenter.WindowState = FormWindowState.Normal;
            WorkCenter.StartPosition = FormStartPosition.CenterParent;
            WorkCenter.Show();
            WorkCenter.BringToFront();
        }

        private void RbtnToolsetup_Click(object sender, EventArgs e)
        {
            frmToolSetup ToolSetup = new frmToolSetup();
            splitContainer1.Panel2.Controls.Clear();
            ToolSetup.TopLevel = false;
            ToolSetup.Parent = this.splitContainer1.Panel2;
            ToolSetup.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ToolSetup);
            ToolSetup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ToolSetup.Width)) / 2), 0);
            ToolSetup.WindowState = FormWindowState.Normal;
            ToolSetup.StartPosition = FormStartPosition.CenterParent;
            ToolSetup.Show();
            ToolSetup.BringToFront();

        }

        private void RbtnScProcess_DoubleClick(object sender, EventArgs e)
        {

           
        }

        private void RbtnScProcess_Click(object sender, EventArgs e)
        {
            FrmProductVcScMapping ProductVcScMapping = new FrmProductVcScMapping();
            splitContainer1.Panel2.Controls.Clear();
            ProductVcScMapping.TopLevel = false;
            ProductVcScMapping.Parent = this.splitContainer1.Panel2;
            ProductVcScMapping.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductVcScMapping);
            ProductVcScMapping.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductVcScMapping.Width)) / 2), 0);
            ProductVcScMapping.WindowState = FormWindowState.Normal;
            ProductVcScMapping.StartPosition = FormStartPosition.CenterParent;
            ProductVcScMapping.Show();
            ProductVcScMapping.BringToFront();
        }

        private void RbtnProcessCostStd_Click(object sender, EventArgs e)
        {
            FrmProcessCostStdTransport Coststandard = new FrmProcessCostStdTransport();
            splitContainer1.Panel2.Controls.Clear();
            Coststandard.TopLevel = false;
            Coststandard.Parent = this.splitContainer1.Panel2;
            Coststandard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Coststandard);
            Coststandard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Coststandard.Width)) / 2), 0);
            Coststandard.WindowState = FormWindowState.Normal;
            Coststandard.StartPosition = FormStartPosition.CenterParent;
            Coststandard.Show();
            Coststandard.BringToFront();
        }

        private void btnPackingCost_Click(object sender, EventArgs e)
        {
            FrmCostofPacking PackingCost = new FrmCostofPacking();
            splitContainer1.Panel2.Controls.Clear();
            PackingCost.TopLevel = false;
            PackingCost.Parent = this.splitContainer1.Panel2;
            PackingCost.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PackingCost);
            PackingCost.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PackingCost.Width)) / 2), 0);
            PackingCost.WindowState = FormWindowState.Normal;
            PackingCost.StartPosition = FormStartPosition.CenterParent;
            PackingCost.Show();
            PackingCost.BringToFront();
        }

        private void RbtnWorkCenterCategory_Click(object sender, EventArgs e)
        {

            FrmWorkCenter WorkCentercate = new FrmWorkCenter();
            splitContainer1.Panel2.Controls.Clear();
            WorkCentercate.TopLevel = false;
            WorkCentercate.Parent = this.splitContainer1.Panel2;
            WorkCentercate.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(WorkCentercate);
            WorkCentercate.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(WorkCentercate.Width)) / 2), 0);
            WorkCentercate.WindowState = FormWindowState.Normal;
            WorkCentercate.StartPosition = FormStartPosition.CenterParent;
            WorkCentercate.Show();
            WorkCentercate.BringToFront();
        }

        private void RbtnQuotpre_Click(object sender, EventArgs e)
        {

            FrmQuotationPreparation QuotP = new FrmQuotationPreparation();
            splitContainer1.Panel2.Controls.Clear();
            QuotP.TopLevel = false;
            QuotP.Parent = this.splitContainer1.Panel2;
            QuotP.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(QuotP);
            QuotP.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(QuotP.Width)) / 2), 0);
            QuotP.WindowState = FormWindowState.Normal;
            QuotP.StartPosition = FormStartPosition.CenterParent;
            QuotP.Show();
            QuotP.BringToFront();
        }

        private void RbtnRmOpen_Click(object sender, EventArgs e)
        {
            RMMaterialOpeningQty Rmopen = new RMMaterialOpeningQty();
            splitContainer1.Panel2.Controls.Clear();
            Rmopen.TopLevel = false;
            Rmopen.Parent = this.splitContainer1.Panel2;
            Rmopen.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Rmopen);
            Rmopen.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Rmopen.Width)) / 2), 0);
            Rmopen.WindowState = FormWindowState.Normal;
            Rmopen.StartPosition = FormStartPosition.CenterParent;
            Rmopen.Show();
            Rmopen.BringToFront();
        }

        private void RbtnOtherMaterialOpen_Click(object sender, EventArgs e)
        {
            OtherMaterialOpeningQty Otheropen = new OtherMaterialOpeningQty();
            splitContainer1.Panel2.Controls.Clear();
            Otheropen.TopLevel = false;
            Otheropen.Parent = this.splitContainer1.Panel2;
            Otheropen.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Otheropen);
            Otheropen.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Otheropen.Width)) / 2), 0);
            Otheropen.WindowState = FormWindowState.Normal;
            Otheropen.StartPosition = FormStartPosition.CenterParent;
            Otheropen.Show();
            Otheropen.BringToFront();
        }

        private void RbtnDepartment_Click(object sender, EventArgs e)
        {

            FrmDepartment Otheropen = new FrmDepartment();
            splitContainer1.Panel2.Controls.Clear();
            Otheropen.TopLevel = false;
            Otheropen.Parent = this.splitContainer1.Panel2;
            Otheropen.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Otheropen);
            Otheropen.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Otheropen.Width)) / 2), 0);
            Otheropen.WindowState = FormWindowState.Normal;
            Otheropen.StartPosition = FormStartPosition.CenterParent;
            Otheropen.Show();
            Otheropen.BringToFront();
        }

        private void RbtnCustSupplies_Click(object sender, EventArgs e)
        {
               FrmCustomerSupplies CustSup = new FrmCustomerSupplies();
              splitContainer1.Panel2.Controls.Clear();
              CustSup.TopLevel = false;
              CustSup.Parent = this.splitContainer1.Panel2;
              CustSup.Dock = DockStyle.None;
              splitContainer1.Panel2.Controls.Add(CustSup);
              CustSup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustSup.Width)) / 2), 0);
              CustSup.WindowState = FormWindowState.Normal;
              CustSup.StartPosition = FormStartPosition.CenterParent;
              CustSup.Show();
              CustSup.BringToFront();
        }

        private void RbtnCostLevel1_Click(object sender, EventArgs e)
        {
            FrmCostControlReport CostCtrl = new FrmCostControlReport();
           
            splitContainer1.Panel2.Controls.Clear();
            CostCtrl.TopLevel = false;
            CostCtrl.Parent = this.splitContainer1.Panel2;
            CostCtrl.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostCtrl);
            CostCtrl.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostCtrl.Width)) / 2), 0);
            CostCtrl.WindowState = FormWindowState.Normal;
            CostCtrl.StartPosition = FormStartPosition.CenterParent;
            CostCtrl.Show();
            CostCtrl.BringToFront();
        }

        private void RbtnCostLevel2_Click(object sender, EventArgs e)
        {
            FrmCostControlLevel2Report CostCtrll2 = new FrmCostControlLevel2Report();
            splitContainer1.Panel2.Controls.Clear();
            CostCtrll2.TopLevel = false;
            CostCtrll2.Parent = this.splitContainer1.Panel2;
            CostCtrll2.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostCtrll2);
            CostCtrll2.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostCtrll2.Width)) / 2), 0);
            CostCtrll2.WindowState = FormWindowState.Normal;
            CostCtrll2.StartPosition = FormStartPosition.CenterParent;
            CostCtrll2.Show();
            CostCtrll2.BringToFront();
        }

        private void RbtnProductCose_Click(object sender, EventArgs e)
        {
            FrmProductCost ProductCost = new FrmProductCost();
            splitContainer1.Panel2.Controls.Clear();
            ProductCost.TopLevel = false;
            ProductCost.Parent = this.splitContainer1.Panel2;
            ProductCost.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductCost);
            ProductCost.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductCost.Width)) / 2), 0);
            ProductCost.WindowState = FormWindowState.Normal;
            ProductCost.StartPosition = FormStartPosition.CenterParent;
            ProductCost.Show();
            ProductCost.BringToFront();
        }

        private void FrmCostingMDInew_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmCostingMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Costing -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnPurchase.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }

        private void RbtnMaterialConsRpt_Click(object sender, EventArgs e)
        {

            MaterialConsumptionReport MATC = new MaterialConsumptionReport();
            splitContainer1.Panel2.Controls.Clear();
            MATC.TopLevel = false;
            MATC.Parent = this.splitContainer1.Panel2;
            MATC.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MATC);
            MATC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MATC.Width)) / 2), 0);
            MATC.WindowState = FormWindowState.Normal;
            MATC.StartPosition = FormStartPosition.CenterParent;
            MATC.Show();
            MATC.BringToFront();
        }

        private void RbtnMainGroupCosting_Click(object sender, EventArgs e)
        {
            FrmMainGroupMasterCost MainGroupCost = new FrmMainGroupMasterCost();
            splitContainer1.Panel2.Controls.Clear();
            MainGroupCost.TopLevel = false;
            MainGroupCost.Parent = this.splitContainer1.Panel2;
            MainGroupCost.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MainGroupCost);
            MainGroupCost.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MainGroupCost.Width)) / 2), 0);
            MainGroupCost.WindowState = FormWindowState.Normal;
            MainGroupCost.StartPosition = FormStartPosition.CenterParent;
            MainGroupCost.Show();
            MainGroupCost.BringToFront();
        }

        private void RbtnSubGroupCosting_Click(object sender, EventArgs e)
        {
            FrmSubGroupCost SubGroupCost = new FrmSubGroupCost();
            splitContainer1.Panel2.Controls.Clear();
            SubGroupCost.TopLevel = false;
            SubGroupCost.Parent = this.splitContainer1.Panel2;
            SubGroupCost.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubGroupCost);
            SubGroupCost.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubGroupCost.Width)) / 2), 0);
            SubGroupCost.WindowState = FormWindowState.Normal;
            SubGroupCost.StartPosition = FormStartPosition.CenterParent;
            SubGroupCost.Show();
            SubGroupCost.BringToFront();
        }

        private void RbtnCashEntry_Click(object sender, EventArgs e)
        {
            CashEntry Cash = new CashEntry();
            splitContainer1.Panel2.Controls.Clear();
            Cash.TopLevel = false;
            Cash.Parent = this.splitContainer1.Panel2;
            Cash.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Cash);
            Cash.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Cash.Width)) / 2), 0);
            Cash.WindowState = FormWindowState.Normal;
            Cash.StartPosition = FormStartPosition.CenterParent;
            Cash.Show();
            Cash.BringToFront();
        }

        private void RbtnPartyExpenseUpload_Click(object sender, EventArgs e)
        {
            frmPartyExpensesUpload PartyUpload = new frmPartyExpensesUpload();
            splitContainer1.Panel2.Controls.Clear();
            PartyUpload.TopLevel = false;
            PartyUpload.Parent = this.splitContainer1.Panel2;
            PartyUpload.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartyUpload);
            PartyUpload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartyUpload.Width)) / 2), 0);
            PartyUpload.WindowState = FormWindowState.Normal;
            PartyUpload.StartPosition = FormStartPosition.CenterParent;
            PartyUpload.Show();
            PartyUpload.BringToFront();
        }

        private void RbtnOtherIncomeUpload_Click(object sender, EventArgs e)
        {
            OtherIncomeUpload OtherIncome = new OtherIncomeUpload();
            splitContainer1.Panel2.Controls.Clear();
            OtherIncome.TopLevel = false;
            OtherIncome.Parent = this.splitContainer1.Panel2;
            OtherIncome.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OtherIncome);
            OtherIncome.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OtherIncome.Width)) / 2), 0);
            OtherIncome.WindowState = FormWindowState.Normal;
            OtherIncome.StartPosition = FormStartPosition.CenterParent;
            OtherIncome.Show();
            OtherIncome.BringToFront();
        }

        private void RbtnCustRetUpload_Click(object sender, EventArgs e)
        {
            frmCustomerReturnUpload CustRetUpload = new frmCustomerReturnUpload();
            splitContainer1.Panel2.Controls.Clear();
            CustRetUpload.TopLevel = false;
            CustRetUpload.Parent = this.splitContainer1.Panel2;
            CustRetUpload.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustRetUpload);
            CustRetUpload.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustRetUpload.Width)) / 2), 0);
            CustRetUpload.WindowState = FormWindowState.Normal;
            CustRetUpload.StartPosition = FormStartPosition.CenterParent;
            CustRetUpload.Show();
            CustRetUpload.BringToFront();
        }

        private void RbtnAssingnCosthead_Click(object sender, EventArgs e)
        {
            frmCostHead CostHead = new frmCostHead();
            splitContainer1.Panel2.Controls.Clear();
            CostHead.TopLevel = false;
            CostHead.Parent = this.splitContainer1.Panel2;
            CostHead.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostHead);
            CostHead.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostHead.Width)) / 2), 0);
            CostHead.WindowState = FormWindowState.Normal;
            CostHead.StartPosition = FormStartPosition.CenterParent;
            CostHead.Show();
            CostHead.BringToFront();
        }

        private void RbtnPLA_Click(object sender, EventArgs e)
        {
            PLAccountReport PLA = new PLAccountReport();
            splitContainer1.Panel2.Controls.Clear();
            PLA.TopLevel = false;
            PLA.Parent = this.splitContainer1.Panel2;
            PLA.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PLA);
            PLA.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PLA.Width)) / 2), 0);
            PLA.WindowState = FormWindowState.Normal;
            PLA.StartPosition = FormStartPosition.CenterParent;
            PLA.Show();
            PLA.BringToFront();
        }

        private void RbtnAccExpManual_Click(object sender, EventArgs e)
        {
            frmAccountsExpense AccExpManual = new frmAccountsExpense();
            splitContainer1.Panel2.Controls.Clear();
            AccExpManual.TopLevel = false;
            AccExpManual.Parent = this.splitContainer1.Panel2;
            AccExpManual.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AccExpManual);
            AccExpManual.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AccExpManual.Width)) / 2), 0);
            AccExpManual.WindowState = FormWindowState.Normal;
            AccExpManual.StartPosition = FormStartPosition.CenterParent;
            AccExpManual.Show();
            AccExpManual.BringToFront();
        }

       
    }
}
