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
    public partial class FrmNONAccountsMDInew : Form
    {
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        SWOTCommon SW = new SWOTCommon();
        
        FrmSubGroup SubGroup = new FrmSubGroup();
        FrmAccountMaster AccountMaster = new FrmAccountMaster();
        FrmCashBank CashMaster = new FrmCashBank();
        //FrmAccountLedger accountledger = new FrmAccountLedger();
        FrmBankPayments BankPayments = new FrmBankPayments();
        //
        FrmReconciliation Reconciliation = new FrmReconciliation();
        FrmChangeSubGroup ChangeSubGroup = new FrmChangeSubGroup();
        FrmBankAccount BankMaster = new FrmBankAccount();
        FrmTdsPaymentVoucher TdsPaymentVoucher = new FrmTdsPaymentVoucher();
        FrmServiceTaxPayment ServiceTaxPayment = new FrmServiceTaxPayment();
        FrmAuditBalanceSheet AuditBalanceSheet = new FrmAuditBalanceSheet();
        FrmCheckBookDetails CheckBookDetails = new FrmCheckBookDetails();
        FrmBankintcalc Bankintcalc = new FrmBankintcalc();
        FrmDepreciation Depreciation = new FrmDepreciation();
        FrmDepreciationMap DepreciationMap = new FrmDepreciationMap();
        FrmSupplierPaymentAdvise SupplierPay = new FrmSupplierPaymentAdvise();
        FrmCostCenter CostCenter = new FrmCostCenter();
        FrmCostCategory CostCategory = new FrmCostCategory();

        FrmScheduleDetails Schedule = new FrmScheduleDetails();
        FrmState State = new FrmState();
        FrmServiceTaxAbatement SertaxAbate = new FrmServiceTaxAbatement();
        FrmTDSCategory TDS = new FrmTDSCategory();
        FrmTDS TDSMaster = new FrmTDS();
        FrmLocation LocationMaster = new FrmLocation();
        FrmTaxGroup TaxGroup = new FrmTaxGroup();
        FrmTaxMaster TaxMasterNew = new FrmTaxMaster();
        FrmRepNew RepNew = new FrmRepNew();
       

        public FrmNONAccountsMDInew()
        {
            InitializeComponent();
        }

        private void ControlsMin()
        {
            SubGroup.Hide();
            AccountMaster.Hide();
            CashMaster.Hide();
            BankPayments.Hide();
            Reconciliation.Hide();
            ChangeSubGroup.Hide();
            BankMaster.Hide();
            TdsPaymentVoucher.Hide();
            AuditBalanceSheet.Hide();
            Bankintcalc.Hide();
            Depreciation.Hide();
            CheckBookDetails.Hide();
            DepreciationMap.Hide();
            CostCenter.Hide();
            TaxMasterNew.Hide();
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
                for (int i = 0; i <= RbnAccounts.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnAccounts.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton)) ;
                        {
                            try
                            {
                                string name = RbnAccounts.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnAccounts.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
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

        private void FrmAccountsMDInew_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmAccountsMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Accounts -" + MdlAuto.StrAccYear;
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
            splitContainer1.SplitterDistance = (RbnAccounts.Height - 5);
            LoadIcons();
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
            
        }
        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnAccounts.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnAccounts.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnAccounts.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnAccounts.Tabs[i].Groups[0].Items[j].Visible = false;
                        
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "rbnbtnTds")
                        {
                            SW.SplitbuttonVisibleFalse(rbnbtnTds);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "rbnbtntax")
                        {
                            SW.SplitbuttonVisibleFalse(rbnbtntax);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnTBReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnTBReport);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnLedgerReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnLedgerReport);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnPaymentReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnPaymentReport);
                        }

                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnJournalReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnJournalReport);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "rbnbtnRegister")   
                        {
                            SW.SplitbuttonVisibleFalse(rbnbtnRegister);
                        }
                         if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnSpOutstanding") 
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSpOutstanding);
                        }
                         
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "Sprbngeneral")
                         {
                             SW.SplitbuttonVisibleFalse(Sprbngeneral);
                         }

                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RSplGSTREturns")
                        {
                            SW.SplitbuttonVisibleFalse(RSplGSTREturns);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RsplTallyFormat")
                        {
                            SW.SplitbuttonVisibleFalse(RsplTallyFormat);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        {
                            SW.SplitbuttonVisibleFalse(ribbonSplitButton1);
                        }
                        

                    }
                    else if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnAccounts.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Accounts", "");
            for (int i = 0; i <= RbnAccounts.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnAccounts.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnAccounts.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnAccounts.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "rbnbtnTds")
                        {
                            SW.SplitbuttonVisibleTrue(rbnbtnTds,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "rbnbtntax")
                        {
                            SW.SplitbuttonVisibleTrue(rbnbtntax,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnTBReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnTBReport,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnLedgerReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnLedgerReport,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnPaymentReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnPaymentReport,Dt);
                        }

                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnJournalReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnJournalReport,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "rbnbtnRegister")
                        {
                            SW.SplitbuttonVisibleTrue(rbnbtnRegister,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RbtnSpOutstanding")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSpOutstanding,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "Sprbngeneral")
                        {
                            SW.SplitbuttonVisibleTrue(Sprbngeneral,Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RSplGSTREturns")
                        {
                            SW.SplitbuttonVisibleTrue(RSplGSTREturns, Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "RsplTallyFormat")
                        {
                            SW.SplitbuttonVisibleTrue(RsplTallyFormat, Dt);
                        }
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                        {
                            SW.SplitbuttonVisibleTrue(ribbonSplitButton1, Dt);
                        }
                        
                    }
                    else if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnAccounts.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }
            }
        }

        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
          int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet, string AccYear)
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
            MdlAuto.StrRptAccYear = AccYear;

        }

        private void RbtnAccountCategory_Click(object sender, EventArgs e)
        {
            AccountCategory AccountCat = new AccountCategory();
            splitContainer1.Panel2.Controls.Clear();
            AccountCat.TopLevel = false;
            AccountCat.Parent = this.splitContainer1.Panel2;
            AccountCat.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AccountCat);
            AccountCat.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AccountCat.Width)) / 2), 0);
            AccountCat.WindowState = FormWindowState.Normal;
            AccountCat.StartPosition = FormStartPosition.CenterParent;
            AccountCat.Show();
            AccountCat.BringToFront();
        }

        private void RbtnGroupHeader_Click(object sender, EventArgs e)
        {
            GroupHeader GroupHead = new GroupHeader();
            splitContainer1.Panel2.Controls.Clear();
            GroupHead.TopLevel = false;
            GroupHead.Parent = this.splitContainer1.Panel2;
            GroupHead.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GroupHead);
            GroupHead.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GroupHead.Width)) / 2), 0);
            GroupHead.WindowState = FormWindowState.Normal;
            GroupHead.StartPosition = FormStartPosition.CenterParent;
            GroupHead.Show();
            GroupHead.BringToFront();
        }

        private void RbtnSubGroup_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SubGroup.TopLevel = false;
            SubGroup.Parent = this.splitContainer1.Panel2;
            SubGroup.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubGroup);
            SubGroup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubGroup.Width)) / 2), 0);
            SubGroup.WindowState = FormWindowState.Normal;
            SubGroup.StartPosition = FormStartPosition.CenterParent;
            SubGroup.Show();
            SubGroup.BringToFront();
        }

        private void RbtnAccountMaster_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AccountMaster.TopLevel = false;
            AccountMaster.Parent = this.splitContainer1.Panel2;
            AccountMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AccountMaster);
            AccountMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AccountMaster.Width)) / 2), 0);
            AccountMaster.WindowState = FormWindowState.Normal;
            AccountMaster.StartPosition = FormStartPosition.CenterParent;
            AccountMaster.Show();
            AccountMaster.BringToFront();
        }

        private void RbtnChangeSubGroup_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ChangeSubGroup.TopLevel = false;
            ChangeSubGroup.Parent = this.splitContainer1.Panel2;
            ChangeSubGroup.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ChangeSubGroup);
            ChangeSubGroup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ChangeSubGroup.Width)) / 2), 0);
            ChangeSubGroup.WindowState = FormWindowState.Normal;
            ChangeSubGroup.StartPosition = FormStartPosition.CenterParent;
            ChangeSubGroup.Show();
            ChangeSubGroup.BringToFront();
        }

        private void RbtnCostCenterCategory_Click(object sender, EventArgs e)
        {
            ControlsMin();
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

        private void RbtnCostCenter_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CostCenter.TopLevel = false;
            CostCenter.Parent = this.splitContainer1.Panel2;
            CostCenter.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostCenter);
            CostCenter.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostCenter.Width)) / 2), 0);
            CostCenter.WindowState = FormWindowState.Normal;
            CostCenter.StartPosition = FormStartPosition.CenterParent;
            CostCenter.Show();
            CostCenter.BringToFront();
        }

        private void RbtnBankMaster_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BankMaster.TopLevel = false;
            BankMaster.Parent = this.splitContainer1.Panel2;
            BankMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BankMaster);
            BankMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BankMaster.Width)) / 2), 0);
            BankMaster.WindowState = FormWindowState.Normal;
            BankMaster.StartPosition = FormStartPosition.CenterParent;
            BankMaster.Show();
            BankMaster.BringToFront();
        }

        private void RbtnCashBank_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CashMaster.TopLevel = false;
            CashMaster.Parent = this.splitContainer1.Panel2;
            CashMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CashMaster);
            CashMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CashMaster.Width)) / 2), 0);
            CashMaster.WindowState = FormWindowState.Normal;
            CashMaster.StartPosition = FormStartPosition.CenterParent;
            CashMaster.Show();
            CashMaster.BringToFront();
        }

        private void RbtnChequeBook_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CheckBookDetails.TopLevel = false;
            CheckBookDetails.Parent = this.splitContainer1.Panel2;
            CheckBookDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CheckBookDetails);
            CheckBookDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CheckBookDetails.Width)) / 2), 0);
            CheckBookDetails.WindowState = FormWindowState.Normal;
            CheckBookDetails.StartPosition = FormStartPosition.CenterParent;
            CheckBookDetails.Show();
            CheckBookDetails.BringToFront();
        }

        private void RbtnDepreciationMapping_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            DepreciationMap.TopLevel = false;
            DepreciationMap.Parent = this.splitContainer1.Panel2;
            DepreciationMap.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DepreciationMap);
            DepreciationMap.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DepreciationMap.Width)) / 2), 0);
            DepreciationMap.WindowState = FormWindowState.Normal;
            DepreciationMap.StartPosition = FormStartPosition.CenterParent;
            DepreciationMap.Show();
            DepreciationMap.BringToFront();
        }

        private void RbtnState_Click(object sender, EventArgs e)
        {
            ControlsMin();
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

        private void RbtnServiceTaxAbatement_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SertaxAbate.TopLevel = false;
            SertaxAbate.Parent = this.splitContainer1.Panel2;
            SertaxAbate.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SertaxAbate);
            SertaxAbate.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SertaxAbate.Width)) / 2), 0);
            SertaxAbate.WindowState = FormWindowState.Normal;
            SertaxAbate.StartPosition = FormStartPosition.CenterParent;
            SertaxAbate.Show();
            SertaxAbate.BringToFront();
        }

        private void RbtnTdsCategory_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TDS.TopLevel = false;
            TDS.Parent = this.splitContainer1.Panel2;
            TDS.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TDS);
            TDS.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TDS.Width)) / 2), 0);
            TDS.WindowState = FormWindowState.Normal;
            TDS.StartPosition = FormStartPosition.CenterParent;
            TDS.Show();
            TDS.BringToFront();
        }

        private void RbtnTDS_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TDSMaster.TopLevel = false;
            TDSMaster.Parent = this.splitContainer1.Panel2;
            TDSMaster.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TDSMaster);
            TDSMaster.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TDSMaster.Width)) / 2), 0);
            TDSMaster.WindowState = FormWindowState.Normal;
            TDSMaster.StartPosition = FormStartPosition.CenterParent;
            TDSMaster.Show();
            TDSMaster.BringToFront();
        }

        private void RbtnLocation_Click(object sender, EventArgs e)
        {
            ControlsMin();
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

        private void RbtnTaxGroup_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TaxGroup.TopLevel = false;
            TaxGroup.Parent = this.splitContainer1.Panel2;
            TaxGroup.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TaxGroup);
            TaxGroup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TaxGroup.Width)) / 2), 0);
            TaxGroup.WindowState = FormWindowState.Normal;
            TaxGroup.StartPosition = FormStartPosition.CenterParent;
            TaxGroup.Show();
            TaxGroup.BringToFront();
        }

        private void RbtnTaxMaster_Click(object sender, EventArgs e)
        {
            FrmTaxMaster TaxMasterNew = new FrmTaxMaster();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TaxMasterNew.TopLevel = false;
            TaxMasterNew.Parent = this.splitContainer1.Panel2;
            TaxMasterNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TaxMasterNew);
            TaxMasterNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TaxMasterNew.Width)) / 2), 0);
            TaxMasterNew.WindowState = FormWindowState.Normal;
            TaxMasterNew.StartPosition = FormStartPosition.CenterParent;
            TaxMasterNew.Show();
            TaxMasterNew.BringToFront();
        }

        private void RmbtnBankPayment_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BankPayments.TopLevel = false;
            BankPayments.Parent = this.splitContainer1.Panel2;
            BankPayments.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BankPayments);
            BankPayments.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BankPayments.Width)) / 2), 0);
            BankPayments.WindowState = FormWindowState.Normal;
            BankPayments.StartPosition = FormStartPosition.CenterParent;
            BankPayments.Show();
            BankPayments.BringToFront();
        }

        private void RmbtnCashPayment_Click(object sender, EventArgs e)
        {
            FrmCashPayments CashPayment = new FrmCashPayments();
            splitContainer1.Panel2.Controls.Clear();
            CashPayment.TopLevel = false;
            CashPayment.Parent = this.splitContainer1.Panel2;
            CashPayment.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CashPayment);
            CashPayment.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CashPayment.Width)) / 2), 0);
            CashPayment.WindowState = FormWindowState.Normal;
            CashPayment.StartPosition = FormStartPosition.CenterParent;
            CashPayment.Show();
            CashPayment.BringToFront();
        }

        private void RmbtnBankReceipt_Click(object sender, EventArgs e)
        {
            FrmBankReceipt BankReceipt = new FrmBankReceipt();
            splitContainer1.Panel2.Controls.Clear();
            BankReceipt.TopLevel = false;
            BankReceipt.Parent = this.splitContainer1.Panel2;
            BankReceipt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BankReceipt);
            BankReceipt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BankReceipt.Width)) / 2), 0);
            BankReceipt.WindowState = FormWindowState.Normal;
            BankReceipt.StartPosition = FormStartPosition.CenterParent;
            BankReceipt.Show();
            BankReceipt.BringToFront();
        }

        private void RmbtnCashReceipt_Click(object sender, EventArgs e)
        {
            FrmCashReceipts CashReceipt = new FrmCashReceipts();
            splitContainer1.Panel2.Controls.Clear();
            CashReceipt.TopLevel = false;
            CashReceipt.Parent = this.splitContainer1.Panel2;
            CashReceipt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CashReceipt);
            CashReceipt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CashReceipt.Width)) / 2), 0);
            CashReceipt.WindowState = FormWindowState.Normal;
            CashReceipt.StartPosition = FormStartPosition.CenterParent;
            CashReceipt.Show();
            CashReceipt.BringToFront();
        }

        private void RbtnPurchaseBill_Click(object sender, EventArgs e)
        {
            FrmPurchesBillEntry PurchesBillEntry = new FrmPurchesBillEntry();
            splitContainer1.Panel2.Controls.Clear();
            PurchesBillEntry.TopLevel = false;
            PurchesBillEntry.Parent = this.splitContainer1.Panel2;
            PurchesBillEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchesBillEntry);
            PurchesBillEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchesBillEntry.Width)) / 2), 0);
            PurchesBillEntry.WindowState = FormWindowState.Normal;
            PurchesBillEntry.StartPosition = FormStartPosition.CenterParent;
            PurchesBillEntry.Show();
            PurchesBillEntry.BringToFront();
        }

        private void RmbtnJournal_Click(object sender, EventArgs e)
        {
            FrmJournal Journal = new FrmJournal();
            splitContainer1.Panel2.Controls.Clear();
            Journal.TopLevel = false;
            Journal.Parent = this.splitContainer1.Panel2;
            Journal.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Journal);
            Journal.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Journal.Width)) / 2), 0);
            Journal.WindowState = FormWindowState.Normal;
            Journal.StartPosition = FormStartPosition.CenterParent;
            Journal.Show();
            Journal.BringToFront();
        }

        private void RbtnCreditNote_Click(object sender, EventArgs e)
        {
            FrmCreditNote CreditNotes = new FrmCreditNote();
            splitContainer1.Panel2.Controls.Clear();
            CreditNotes.TopLevel = false;
            CreditNotes.Parent = this.splitContainer1.Panel2;
            CreditNotes.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CreditNotes);
            CreditNotes.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CreditNotes.Width)) / 2), 0);
            CreditNotes.WindowState = FormWindowState.Normal;
            CreditNotes.StartPosition = FormStartPosition.CenterParent;
            CreditNotes.Show();
            CreditNotes.BringToFront();
        }

        private void RbtnDebitNote_Click(object sender, EventArgs e)
        {
            FrmDebitNote DebitNotes = new FrmDebitNote();
            splitContainer1.Panel2.Controls.Clear();
            DebitNotes.TopLevel = false;
            DebitNotes.Parent = this.splitContainer1.Panel2;
            DebitNotes.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DebitNotes);
            DebitNotes.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DebitNotes.Width)) / 2), 0);
            DebitNotes.WindowState = FormWindowState.Normal;
            DebitNotes.StartPosition = FormStartPosition.CenterParent;
            DebitNotes.Show();
            DebitNotes.BringToFront();
        }

        private void RbtnReconciliation_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Reconciliation.TopLevel = false;
            Reconciliation.Parent = this.splitContainer1.Panel2;
            Reconciliation.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Reconciliation);
            Reconciliation.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Reconciliation.Width)) / 2), 0);
            Reconciliation.WindowState = FormWindowState.Normal;
            Reconciliation.StartPosition = FormStartPosition.CenterParent;
            Reconciliation.Show();
            Reconciliation.BringToFront();
        }


        private void RbtnCalculator_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("calc");
        }

        private void RmbtnOpenTBReport_Click(object sender, EventArgs e)
        {
            FrmReport Reports = new FrmReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RptTrailBalsOpen", "Tbl_TrailBalance", "Reports\\TrailBalanceGrp.rpt", "Particulars", "Particulars", "Reports\\TrailBalanceGrp.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Opening", 1, "");
            Reports.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Reports.Width)) / 2), 0);
            Reports.MdiParent = this;
            Reports.TopLevel = false;
            Reports.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Reports);
            Reports.WindowState = FormWindowState.Normal;
            Reconciliation.StartPosition = FormStartPosition.CenterParent;
            Reports.Show();
            Reports.BringToFront();
        }

        private void RmbtnAbstractTBReport_Click(object sender, EventArgs e)
        {
            FrmReport Reports1 = new FrmReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RptTrailBals", "Tbl_TrailBalance", "Reports\\TrailBalanceGrp.rpt", "Particulars", "Particulars", "Reports\\TrailBalanceGrp.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Abstract", 1, "AccountYear");
            Reports1.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Reports1.Width)) / 2), 0);
            Reports1.MdiParent = this;
            Reports1.TopLevel = false;
            Reports1.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Reports1);
            Reports1.WindowState = FormWindowState.Normal;
            Reconciliation.StartPosition = FormStartPosition.CenterParent;
            Reports1.Show();
            Reports1.BringToFront();
        }

        private void RmbtnDetailedTBReport_Click(object sender, EventArgs e)
        {


            FrmTrialBalance trialbal = new FrmTrialBalance();
            splitContainer1.Panel2.Controls.Clear();
            trialbal.TopLevel = false;
            trialbal.Parent = this.splitContainer1.Panel2;
            trialbal.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(trialbal);
            trialbal.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(trialbal.Width)) / 2), 0);
            trialbal.WindowState = FormWindowState.Normal;
            trialbal.StartPosition = FormStartPosition.CenterParent;
            trialbal.Show();
            trialbal.BringToFront();
        }

        private void RmbtnLedgerAbstractReport_Click(object sender, EventArgs e)
        {
            FrmAccountLedger AccountsLedger = new FrmAccountLedger();
            splitContainer1.Panel2.Controls.Clear();
            AccountsLedger.TopLevel = false;
            AccountsLedger.Parent = this.splitContainer1.Panel2;
            AccountsLedger.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AccountsLedger);
            AccountsLedger.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AccountsLedger.Width)) / 2), 0);
            AccountsLedger.WindowState = FormWindowState.Normal;
            AccountsLedger.StartPosition = FormStartPosition.CenterParent;
            AccountsLedger.Show();
            AccountsLedger.BringToFront();
        }

        private void RmbtnLedgerDetail_Click(object sender, EventArgs e)
        {
            FrmLedger LedgerDetails = new FrmLedger();
            splitContainer1.Panel2.Controls.Clear();
            LedgerDetails.TopLevel = false;
            LedgerDetails.Parent = this.splitContainer1.Panel2;
            LedgerDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(LedgerDetails);
            LedgerDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(LedgerDetails.Width)) / 2), 0);
            LedgerDetails.WindowState = FormWindowState.Normal;
            LedgerDetails.StartPosition = FormStartPosition.CenterParent;
            LedgerDetails.Show();
            LedgerDetails.BringToFront();
        }

        private void RmbtnBankPaymentReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Bankpayment", "Tbl_BankPaymentHt", "Reports\\BankPayment.rpt", "VoucherNo", "Voucher No", "Reports\\BankPayment.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Bank Payment", 1, "AccountYear");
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

        private void RmbtnCashPaymentReport_Click(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CashPayment", "Tbl_CashPaymentHt", "Reports\\CashPayment.rpt", "VoucherNo", "Voucher No", "Reports\\CashPayment.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Cash Payment", 1, "AccountYear");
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

        private void RmbtnAssetJournalReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("AssetJournal", "Tbl_PurchaseBillCapHd", "Reports\\AssetJournal.rpt", "VoucherNo", "Voucher No", "Reports\\AssetJournal.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Asset Journal", 1, "AccountYear");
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

        private void RmbtnExpenseJournalReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ExpenseJournal", "Tbl_ExpenseJournalHt", "Reports\\ExpensesJournal.rpt", "VoucherNo", "Voucher No", "Reports\\ExpensesJournal.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Expense Journal", 1, "AccountYear");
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

        private void RmbtnGeneralJournalReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("GenJournal", "Tbl_GeneralJournalHd", "Reports\\GenJournal.rpt", "VocherNo", "Voucher No", "Reports\\GenJournal.rpt", "VocherDate", "Voucher Date", 0, "VocherDate", 0, 0, 0, "", "", "", "", 0, "General Journal", 1, "AccountYear");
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

        

        private void RbtnContraReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Contra", "Tbl_ContraEntry", "Reports\\Contra.rpt", "VoucherNo", "Voucher No", "Reports\\Contra.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Contra", 1, "AccountYear");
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

        private void RbtnContra_Click(object sender, EventArgs e)
        {
            FrmContraEntry ContraEntry = new FrmContraEntry();
            splitContainer1.Panel2.Controls.Clear();
            ContraEntry.TopLevel = false;
            ContraEntry.Parent = this.splitContainer1.Panel2;
            ContraEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ContraEntry);
            ContraEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ContraEntry.Width)) / 2), 0);
            ContraEntry.WindowState = FormWindowState.Normal;
            ContraEntry.StartPosition = FormStartPosition.CenterParent;
            ContraEntry.Show();
            ContraEntry.BringToFront();
        }

        private void RbnBtnMISBRS_Click(object sender, EventArgs e)
        {
            FrmMISBRS misBRS = new FrmMISBRS();
            splitContainer1.Panel2.Controls.Clear();
            misBRS.TopLevel = false;
            misBRS.Parent = this.splitContainer1.Panel2;
            misBRS.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(misBRS);
            misBRS.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(misBRS.Width)) / 2), 0);
            misBRS.WindowState = FormWindowState.Normal;
            misBRS.StartPosition = FormStartPosition.CenterParent;
            misBRS.Show();
            misBRS.BringToFront();
        }

        private void RbnBtnProfitandLoss_Click(object sender, EventArgs e)
        {
            FrmAuditBalanceSheet BalSheet = new FrmAuditBalanceSheet();
            splitContainer1.Panel2.Controls.Clear();
            BalSheet.TopLevel = false;
            BalSheet.Parent = this.splitContainer1.Panel2;
            BalSheet.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BalSheet);
            BalSheet.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BalSheet.Width)) / 2), 0);
            BalSheet.WindowState = FormWindowState.Normal;
            BalSheet.StartPosition = FormStartPosition.CenterParent;
            BalSheet.Show();
            BalSheet.BringToFront();
        }

        private void RBNBtnBRSOpen_Click(object sender, EventArgs e)
        {
            FrmBRSOpen BRSOpen = new FrmBRSOpen();
            splitContainer1.Panel2.Controls.Clear();
            BRSOpen.TopLevel = false;
            BRSOpen.Parent = this.splitContainer1.Panel2;
            BRSOpen.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BRSOpen);
            BRSOpen.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BRSOpen.Width)) / 2), 0);
            BRSOpen.WindowState = FormWindowState.Normal;
            BRSOpen.StartPosition = FormStartPosition.CenterParent;
            BRSOpen.Show();
            BRSOpen.BringToFront();
        }

        private void RBNBtnClosingStock_Click(object sender, EventArgs e)
        {
           
        }

        private void RBNbtnClosingStk_Click(object sender, EventArgs e)
        {
            FrmClosingStock closingstk = new FrmClosingStock();
            splitContainer1.Panel2.Controls.Clear();
            closingstk.TopLevel = false;
            closingstk.Parent = this.splitContainer1.Panel2;
            closingstk.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(closingstk);
            closingstk.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(closingstk.Width)) / 2), 0);
            closingstk.WindowState = FormWindowState.Normal;
            closingstk.StartPosition = FormStartPosition.CenterParent;
            closingstk.Show();
            closingstk.BringToFront();
        }

        private void RBNBtnDayBook_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBtnAccountYrtrans_Click(object sender, EventArgs e)
        {
            FrmAccYearTransfer AccYearTrans = new FrmAccYearTransfer();
            splitContainer1.Panel2.Controls.Clear();
            AccYearTrans.TopLevel = false;
            AccYearTrans.Parent = this.splitContainer1.Panel2;
            AccYearTrans.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AccYearTrans);
            AccYearTrans.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AccYearTrans.Width)) / 2), 0);
            AccYearTrans.WindowState = FormWindowState.Normal;
            AccYearTrans.StartPosition = FormStartPosition.CenterParent;
            AccYearTrans.Show();
            AccYearTrans.BringToFront();
        }

        private void RbnBtnSalesRegister_Click(object sender, EventArgs e)
        {
            SalesRegister InvReport = new SalesRegister();
           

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

        private void RbnBtnPurchaseRegister_Click(object sender, EventArgs e)
        {
            PurchaseRegister PoSummRpt = new PurchaseRegister();
            splitContainer1.Panel2.Controls.Clear();
            PoSummRpt.TopLevel = false;
            PoSummRpt.Parent = this.splitContainer1.Panel2;
            PoSummRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PoSummRpt);
            PoSummRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PoSummRpt.Width)) / 2), 0);
            PoSummRpt.WindowState = FormWindowState.Normal;
            PoSummRpt.StartPosition = FormStartPosition.CenterParent;
            PoSummRpt.Show();
            PoSummRpt.BringToFront();
        }

        private void RbnBtnCenvatRegister_Click(object sender, EventArgs e)
        {
            CenvatRegister CenvatReg = new CenvatRegister();
            splitContainer1.Panel2.Controls.Clear();
            CenvatReg.TopLevel = false;
            CenvatReg.Parent = this.splitContainer1.Panel2;
            CenvatReg.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CenvatReg);
            CenvatReg.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CenvatReg.Width)) / 2), 0);
            CenvatReg.WindowState = FormWindowState.Normal;
            CenvatReg.StartPosition = FormStartPosition.CenterParent;
            CenvatReg.Show();
            CenvatReg.BringToFront();
        }


        private void RbtnTDSReport_Click(object sender, EventArgs e)
        {
         

        }

        private void RbtnTurnOverReport_Click(object sender, EventArgs e)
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

        private void RBtnBRSReport_Click(object sender, EventArgs e)
        {
           

        }

        private void RmbtnDebitNote_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("DNote", "Tbl_DebitNoteHt", "Reports\\debiltNote.rpt", "DebitNoteNo", "DebitNote No", "Reports\\debiltNote.rpt", "DebitNoteDate", "DebitNote Date", 0, "DebitNoteDate", 0, 0, 0, "", "", "", "", 0, "Debit Note", 1, "AccountYear");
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


        private void RbtnCreditNoteRep_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CNote", "Tbl_CreditNoteHt", "Reports\\CreditNote.rpt", "CreditNoteNo", "CreditNote No", "Reports\\CreditNote.rpt", "CreditNoteDate", "CreditNote Date", 0, "CreditNoteDate", 0, 0, 0, "", "", "", "", 0, "Credit Note", 1, "AccountYear");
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

        private void rbtnPurBillReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PurchesBill", "Tbl_PurchaseBillHd", "Reports\\PurchesBill.rpt", "VoucherNo", "Voucher No", "Reports\\PurchesBill.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Purches Bill", 1, "AccountYear");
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

        private void RBtnContraRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Contra", "Tbl_ContraEntry", "Reports\\Contra.rpt", "VoucherNo", "Voucher No", "Reports\\Contra.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Contra", 1, "AccountYear");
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

        private void RbtnImportPurBillRep_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PurchesBillImport", "Tbl_PurBillImporthd", "Reports\\PurchesBillimport.rpt", "VoucherNo", "Voucher No", "Reports\\PurchesBillimport.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Import Purchase Bill", 1, "AccountYear");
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

        private void RbtnSubCategory_Click(object sender, EventArgs e)
        {

            FrmSubCategory debitNotepen = new FrmSubCategory();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            debitNotepen.TopLevel = false;
            debitNotepen.Parent = this.splitContainer1.Panel2;
            debitNotepen.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(debitNotepen);
            debitNotepen.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(debitNotepen.Width)) / 2), 0);
            debitNotepen.WindowState = FormWindowState.Normal;
            debitNotepen.StartPosition = FormStartPosition.CenterParent;
            debitNotepen.Show();
            debitNotepen.BringToFront();

        }


        private void RBtnChequeRelease_Click(object sender, EventArgs e)
        {

            FrmCheckRelease chequeRelease = new FrmCheckRelease();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            chequeRelease.TopLevel = false;
            chequeRelease.Parent = this.splitContainer1.Panel2;
            chequeRelease.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(chequeRelease);
            chequeRelease.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(chequeRelease.Width)) / 2), 0);
            chequeRelease.WindowState = FormWindowState.Normal;
            chequeRelease.StartPosition = FormStartPosition.CenterParent;
            chequeRelease.Show();
            chequeRelease.BringToFront();

        }

        private void RbtnLedgerReport_Click(object sender, EventArgs e)
        {

        }

        private void RmbtnBankvocher_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("BankReceipt", "Tbl_BankReceiptHt", "Reports\\BankReceipt.rpt", "VoucherNo", "Voucher No", "Reports\\BankReceipt.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Bank Receipt", 1, "AccountYear");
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


        private void Rmbtncashvocher_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CashReceipt", "Tbl_CashReceiptHt", "Reports\\CashReceipt.rpt", "VoucherNo", "Voucher No", "Reports\\CashReceipt.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Cash Receipt", 1, "AccountYear");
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

        private void RbnBtnSeriveInputNew_Click(object sender, EventArgs e)
        {
            ServiceRegister ServiceReg = new ServiceRegister();
            splitContainer1.Panel2.Controls.Clear();
            ServiceReg.TopLevel = false;
            ServiceReg.Parent = this.splitContainer1.Panel2;
            ServiceReg.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ServiceReg);
            ServiceReg.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ServiceReg.Width)) / 2), 0);
            ServiceReg.WindowState = FormWindowState.Normal;
            ServiceReg.StartPosition = FormStartPosition.CenterParent;
            ServiceReg.Show();
            ServiceReg.BringToFront();
        }

        private void SpBtnOutReceivable_Click(object sender, EventArgs e)
        {
            FrmNonCustomerReceivable CustRece = new FrmNonCustomerReceivable();
            splitContainer1.Panel2.Controls.Clear();
            CustRece.TopLevel = false;
            CustRece.Parent = this.splitContainer1.Panel2;
            CustRece.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustRece);
            CustRece.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustRece.Width)) / 2), 0);
            CustRece.WindowState = FormWindowState.Normal;
            CustRece.StartPosition = FormStartPosition.CenterParent;
            CustRece.Show();
            CustRece.BringToFront();
        }

        private void SpBtnOutPayable_Click(object sender, EventArgs e)
        {
            FrmNonSupplierPayable SupplierPayable = new FrmNonSupplierPayable();
            splitContainer1.Panel2.Controls.Clear();
            SupplierPayable.TopLevel = false;
            SupplierPayable.Parent = this.splitContainer1.Panel2;
            SupplierPayable.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SupplierPayable);
            SupplierPayable.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SupplierPayable.Width)) / 2), 0);
            SupplierPayable.WindowState = FormWindowState.Normal;
            SupplierPayable.StartPosition = FormStartPosition.CenterParent;
            SupplierPayable.Show();
            SupplierPayable.BringToFront();
        }

        private void spasset_Click(object sender, EventArgs e)
        {
            FrmAssetDetailRpt AssetReport = new FrmAssetDetailRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AssetReport.TopLevel = false;
            AssetReport.Parent = this.splitContainer1.Panel2;
            AssetReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AssetReport);
            AssetReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AssetReport.Width)) / 2), 0);
            AssetReport.WindowState = FormWindowState.Normal;
            AssetReport.StartPosition = FormStartPosition.CenterParent;
            AssetReport.Show();
            AssetReport.BringToFront();
        }

        private void spcostcenter_Click(object sender, EventArgs e)
        {
            frmCostCenterRpt CostCenterRpt = new frmCostCenterRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CostCenterRpt.TopLevel = false;
            CostCenterRpt.Parent = this.splitContainer1.Panel2;
            CostCenterRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CostCenterRpt);
            CostCenterRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CostCenterRpt.Width)) / 2), 0);
            CostCenterRpt.WindowState = FormWindowState.Normal;
            CostCenterRpt.StartPosition = FormStartPosition.CenterParent;
            CostCenterRpt.Show();
            CostCenterRpt.BringToFront();
        }

        private void spdebitpending_Click(object sender, EventArgs e)
        {
            FrmDebitNotePend debitNotepen = new FrmDebitNotePend();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            debitNotepen.TopLevel = false;
            debitNotepen.Parent = this.splitContainer1.Panel2;
            debitNotepen.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(debitNotepen);
            debitNotepen.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(debitNotepen.Width)) / 2), 0);
            debitNotepen.WindowState = FormWindowState.Normal;
            debitNotepen.StartPosition = FormStartPosition.CenterParent;
            debitNotepen.Show();
            debitNotepen.BringToFront();
        }

        private void spbrs_Click(object sender, EventArgs e)
        {
            FrmBRSReport BRSReport = new FrmBRSReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BRSReport.TopLevel = false;
            BRSReport.Parent = this.splitContainer1.Panel2;
            BRSReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BRSReport);
            BRSReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BRSReport.Width)) / 2), 0);
            BRSReport.WindowState = FormWindowState.Normal;
            BRSReport.StartPosition = FormStartPosition.CenterParent;
            BRSReport.Show();
            BRSReport.BringToFront();
        }

        private void sptds_Click(object sender, EventArgs e)
        {
            FrmTDSPayRpt TDSPayRpt = new FrmTDSPayRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            TDSPayRpt.TopLevel = false;
            TDSPayRpt.Parent = this.splitContainer1.Panel2;
            TDSPayRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TDSPayRpt);
            TDSPayRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TDSPayRpt.Width)) / 2), 0);
            TDSPayRpt.WindowState = FormWindowState.Normal;
            TDSPayRpt.StartPosition = FormStartPosition.CenterParent;
            TDSPayRpt.Show();
            TDSPayRpt.BringToFront();
        }

        private void spdaybook_Click(object sender, EventArgs e)
        {
            FrmDayBook DayBook = new FrmDayBook();
            splitContainer1.Panel2.Controls.Clear();
            DayBook.TopLevel = false;
            DayBook.Parent = this.splitContainer1.Panel2;
            DayBook.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(DayBook);
            DayBook.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(DayBook.Width)) / 2), 0);
            DayBook.WindowState = FormWindowState.Normal;
            DayBook.StartPosition = FormStartPosition.CenterParent;
            DayBook.Show();
            DayBook.BringToFront();
        }

        private void spserpayable_Click(object sender, EventArgs e)
        {
            ServicePayableReport CashFlow = new ServicePayableReport();
            splitContainer1.Panel2.Controls.Clear();
            CashFlow.TopLevel = false;
            CashFlow.Parent = this.splitContainer1.Panel2;
            CashFlow.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CashFlow);
            CashFlow.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CashFlow.Width)) / 2), 0);
            CashFlow.WindowState = FormWindowState.Normal;
            CashFlow.StartPosition = FormStartPosition.CenterParent;
            CashFlow.Show();
            CashFlow.BringToFront();
        }

        private void spServiceCredit_Click(object sender, EventArgs e)
        {
            ServiceRegister CashFlow = new ServiceRegister();
            splitContainer1.Panel2.Controls.Clear();
            CashFlow.TopLevel = false;
            CashFlow.Parent = this.splitContainer1.Panel2;
            CashFlow.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CashFlow);
            CashFlow.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CashFlow.Width)) / 2), 0);
            CashFlow.WindowState = FormWindowState.Normal;
            CashFlow.StartPosition = FormStartPosition.CenterParent;
            CashFlow.Show();
            CashFlow.BringToFront();
        }

        private void spCashFlow_Click(object sender, EventArgs e)
        {
            FrmCashFlow CashFlow = new FrmCashFlow();
            splitContainer1.Panel2.Controls.Clear();
            CashFlow.TopLevel = false;
            CashFlow.Parent = this.splitContainer1.Panel2;
            CashFlow.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CashFlow);
            CashFlow.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CashFlow.Width)) / 2), 0);
            CashFlow.WindowState = FormWindowState.Normal;
            CashFlow.StartPosition = FormStartPosition.CenterParent;
            CashFlow.Show();
            CashFlow.BringToFront();
        }

        private void SbtnOtherAcc_Click(object sender, EventArgs e)
        {

            FrmOtherReceivable OtherReceivable = new FrmOtherReceivable();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            OtherReceivable.TopLevel = false;
            OtherReceivable.Parent = this.splitContainer1.Panel2;
            OtherReceivable.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OtherReceivable);
            OtherReceivable.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OtherReceivable.Width)) / 2), 0);
            OtherReceivable.WindowState = FormWindowState.Normal;
            OtherReceivable.StartPosition = FormStartPosition.CenterParent;
            OtherReceivable.Show();
            OtherReceivable.BringToFront();
        }

        private void RBNUNASSIGNED_Click(object sender, EventArgs e)
        {
            FrmUnAssignedRpt UnAssignedRpt = new FrmUnAssignedRpt();
            splitContainer1.Panel2.Controls.Clear();
            UnAssignedRpt.TopLevel = false;
            UnAssignedRpt.Parent = this.splitContainer1.Panel2;
            UnAssignedRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(UnAssignedRpt);
            UnAssignedRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(UnAssignedRpt.Width)) / 2), 0);
            UnAssignedRpt.WindowState = FormWindowState.Normal;
            UnAssignedRpt.StartPosition = FormStartPosition.CenterParent;
            UnAssignedRpt.Show();
            UnAssignedRpt.BringToFront();

        }

        private void RbnLegderMapping_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnPbillPending_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmPurchasBillPend PurchasBillPend = new FrmPurchasBillPend();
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

        private void RbtnTallyPur_Click(object sender, EventArgs e)
        {
            ControlsMin();
            PurchaseBillTally TallyPurchase = new PurchaseBillTally();
            splitContainer1.Panel2.Controls.Clear();
            TallyPurchase.TopLevel = false;
            TallyPurchase.Parent = this.splitContainer1.Panel2;
            TallyPurchase.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TallyPurchase);
            TallyPurchase.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TallyPurchase.Width)) / 2), 0);
            TallyPurchase.WindowState = FormWindowState.Normal;
            TallyPurchase.StartPosition = FormStartPosition.CenterParent;
            TallyPurchase.Show();
            TallyPurchase.BringToFront();
        }

        private void RbtnPurchaseBillVoucher_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("PurchaseBillVoucher", "Tbl_PurchaseBillHd", "Reports\\PurchaseBillNew.rpt", "VoucherNo", "Voucher No", "Reports\\PurchaseBillNew.rpt", "VoucherDate", "", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Purchase Bill Voucher", 1, "");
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

        private void RbtnPBillGSt_Click(object sender, EventArgs e)
        {
            FrmPurchesBillEntryGST PurchasebillGst = new FrmPurchesBillEntryGST();
            splitContainer1.Panel2.Controls.Clear();
            PurchasebillGst.TopLevel = false;
            PurchasebillGst.Parent = this.splitContainer1.Panel2;
            PurchasebillGst.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchasebillGst);
            PurchasebillGst.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchasebillGst.Width)) / 2), 0);
            PurchasebillGst.WindowState = FormWindowState.Normal;
            PurchasebillGst.StartPosition = FormStartPosition.CenterParent;
            PurchasebillGst.Show();
            PurchasebillGst.BringToFront();
        }

        private void RbtnGSTOnlineReturns_Click(object sender, EventArgs e)
        {


            FrmGSTOnlineReturns GSTOnlineReturns = new FrmGSTOnlineReturns();
            splitContainer1.Panel2.Controls.Clear();
            GSTOnlineReturns.TopLevel = false;
            GSTOnlineReturns.Parent = this.splitContainer1.Panel2;
            GSTOnlineReturns.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GSTOnlineReturns);
            GSTOnlineReturns.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GSTOnlineReturns.Width)) / 2), 0);
            GSTOnlineReturns.WindowState = FormWindowState.Normal;
            GSTOnlineReturns.StartPosition = FormStartPosition.CenterParent;
            GSTOnlineReturns.Show();
            GSTOnlineReturns.BringToFront();

        }

        private void RbtnImportBillGST_Click(object sender, EventArgs e)
        {
            FrmImportPurchaseBillGST ImportPBill = new FrmImportPurchaseBillGST();
            splitContainer1.Panel2.Controls.Clear();
            ImportPBill.TopLevel = false;
            ImportPBill.Parent = this.splitContainer1.Panel2;
            ImportPBill.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ImportPBill);
            ImportPBill.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ImportPBill.Width)) / 2), 0);
            ImportPBill.WindowState = FormWindowState.Normal;
            ImportPBill.StartPosition = FormStartPosition.CenterParent;
            ImportPBill.Show();
            ImportPBill.BringToFront();

        }

        private void RbtnExpJournalGST_Click(object sender, EventArgs e)
        {

            FrmExpenseJournalGST EJGST = new FrmExpenseJournalGST();
            splitContainer1.Panel2.Controls.Clear();
            EJGST.TopLevel = false;
            EJGST.Parent = this.splitContainer1.Panel2;
            EJGST.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EJGST);
            EJGST.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EJGST.Width)) / 2), 0);
            EJGST.WindowState = FormWindowState.Normal;
            EJGST.StartPosition = FormStartPosition.CenterParent;
            EJGST.Show();
            EJGST.BringToFront();

        }

        private void RbtnInvPurchaseGstReturns_Click(object sender, EventArgs e)
        {

            FrmGSTPurchaseOnlineReturns GSTOnlineReturns = new FrmGSTPurchaseOnlineReturns();
            splitContainer1.Panel2.Controls.Clear();
            GSTOnlineReturns.TopLevel = false;
            GSTOnlineReturns.Parent = this.splitContainer1.Panel2;
            GSTOnlineReturns.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GSTOnlineReturns);
            GSTOnlineReturns.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GSTOnlineReturns.Width)) / 2), 0);
            GSTOnlineReturns.WindowState = FormWindowState.Normal;
            GSTOnlineReturns.StartPosition = FormStartPosition.CenterParent;
            GSTOnlineReturns.Show();
            GSTOnlineReturns.BringToFront();

            
        }

        private void RbtnInvSalesGStReturns_Click(object sender, EventArgs e)
        {


            FrmGSTOnlineReturns GSTOnlineReturns = new FrmGSTOnlineReturns();
            splitContainer1.Panel2.Controls.Clear();
            GSTOnlineReturns.TopLevel = false;
            GSTOnlineReturns.Parent = this.splitContainer1.Panel2;
            GSTOnlineReturns.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GSTOnlineReturns);
            GSTOnlineReturns.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GSTOnlineReturns.Width)) / 2), 0);
            GSTOnlineReturns.WindowState = FormWindowState.Normal;
            GSTOnlineReturns.StartPosition = FormStartPosition.CenterParent;
            GSTOnlineReturns.Show();
            GSTOnlineReturns.BringToFront();

        }

        private void RbtnGroupSummary_Click(object sender, EventArgs e)
        {


            frmGroupSummaryRpt GrpSumReport = new frmGroupSummaryRpt();
            splitContainer1.Panel2.Controls.Clear();
            GrpSumReport.TopLevel = false;
            GrpSumReport.Parent = this.splitContainer1.Panel2;
            GrpSumReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GrpSumReport);
            GrpSumReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GrpSumReport.Width)) / 2), 0);
            GrpSumReport.WindowState = FormWindowState.Normal;
            GrpSumReport.StartPosition = FormStartPosition.CenterParent;
            GrpSumReport.Show();
            GrpSumReport.BringToFront();

        }

        private void RbtnGSTR3B_Click(object sender, EventArgs e)
        {

            FrmGSTR GSTR = new FrmGSTR();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GSTR.TopLevel = false;
            GSTR.Parent = this.splitContainer1.Panel2;
            GSTR.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GSTR);
            GSTR.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GSTR.Width)) / 2), 0);
            GSTR.WindowState = FormWindowState.Normal;
            GSTR.StartPosition = FormStartPosition.CenterParent;
            GSTR.Show();
            GSTR.BringToFront();
        }

        private void RbtnAdjusterDetails_Click(object sender, EventArgs e)
        {
            FrmAdjusterDetails AD = new FrmAdjusterDetails();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AD.TopLevel = false;
            AD.Parent = this.splitContainer1.Panel2;
            AD.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AD);
            AD.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AD.Width)) / 2), 0);
            AD.WindowState = FormWindowState.Normal;
            AD.StartPosition = FormStartPosition.CenterParent;
            AD.Show();
            AD.BringToFront();
        }

        private void RbtnPayment_Click(object sender, EventArgs e)
        {
            MdlAuto.Accounts = 1;
            FrmReceipts P = new FrmReceipts();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            P.TopLevel = false;
            P.Parent = this.splitContainer1.Panel2;
            P.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(P);
            P.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(P.Width)) / 2), 0);
            P.WindowState = FormWindowState.Normal;
            P.StartPosition = FormStartPosition.CenterParent;
            P.Show();
            P.BringToFront();
        }

        private void RbtnAuditPurchaseFrmt_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 5;
            FrmRegisterReport P = new FrmRegisterReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            P.TopLevel = false;
            P.Parent = this.splitContainer1.Panel2;
            P.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(P);
            P.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(P.Width)) / 2), 0);
            P.WindowState = FormWindowState.Normal;
            P.StartPosition = FormStartPosition.CenterParent;
            P.Show();
            P.BringToFront();
        }

        private void RbtnReceipt_Click(object sender, EventArgs e)
        {
            MdlAuto.Accounts = 0;
            FrmReceipts R = new FrmReceipts();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            R.TopLevel = false;
            R.Parent = this.splitContainer1.Panel2;
            R.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(R);
            R.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(R.Width)) / 2), 0);
            R.WindowState = FormWindowState.Normal;
            R.StartPosition = FormStartPosition.CenterParent;
            R.Show();
            R.BringToFront();
        }

        private void RbtnPurchaseBill_Click_1(object sender, EventArgs e)
        {
            FrmPurchesBillEntryGST PurchasebillGst = new FrmPurchesBillEntryGST();
            splitContainer1.Panel2.Controls.Clear();
            PurchasebillGst.TopLevel = false;
            PurchasebillGst.Parent = this.splitContainer1.Panel2;
            PurchasebillGst.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchasebillGst);
            PurchasebillGst.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchasebillGst.Width)) / 2), 0);
            PurchasebillGst.WindowState = FormWindowState.Normal;
            PurchasebillGst.StartPosition = FormStartPosition.CenterParent;
            PurchasebillGst.Show();
            PurchasebillGst.BringToFront();
        }

        private void RbtnBillType_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmBillType NAPBGST = new FrmBillType();
            splitContainer1.Panel2.Controls.Clear();
            NAPBGST.TopLevel = false;
            NAPBGST.Parent = this.splitContainer1.Panel2;
            NAPBGST.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NAPBGST);
            NAPBGST.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NAPBGST.Width)) / 2), 0);
            NAPBGST.WindowState = FormWindowState.Normal;
            NAPBGST.StartPosition = FormStartPosition.CenterParent;
            NAPBGST.Show();
            NAPBGST.BringToFront();
        }

        private void RbtnCreditNote_Click_1(object sender, EventArgs e)
        {
            FrmNonAccCreditNote NACN = new FrmNonAccCreditNote();
            splitContainer1.Panel2.Controls.Clear();
            NACN.TopLevel = false;
            NACN.Parent = this.splitContainer1.Panel2;
            NACN.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NACN);
            NACN.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NACN.Width)) / 2), 0);
            NACN.WindowState = FormWindowState.Normal;
            NACN.StartPosition = FormStartPosition.CenterParent;
            NACN.Show();
            NACN.BringToFront();

        }

        private void RbtnDebitNote_Click_1(object sender, EventArgs e)
        {
            FrmNonAccontsDebitNote NADN = new FrmNonAccontsDebitNote();
            splitContainer1.Panel2.Controls.Clear();
            NADN.TopLevel = false;
            NADN.Parent = this.splitContainer1.Panel2;
            NADN.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NADN);
            NADN.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NADN.Width)) / 2), 0);
            NADN.WindowState = FormWindowState.Normal;
            NADN.StartPosition = FormStartPosition.CenterParent;
            NADN.Show();
            NADN.BringToFront();
        }

        private void RbtnSalesRegister_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 0;
            FrmRegisterReport MainBrk = new FrmRegisterReport();
            MainBrk.WindowState = FormWindowState.Maximized;
            MainBrk.Show();
            MainBrk.BringToFront();  
        }

        private void RbtnTallyPaymentdetails_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 1;
            FrmRegisterReport MainBrk = new FrmRegisterReport();
            MainBrk.WindowState = FormWindowState.Maximized;
            MainBrk.Show();
            MainBrk.BringToFront();  
        }

        private void RbtnTallyPurchaseRegister_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 2;
            FrmRegisterReport MainBrk = new FrmRegisterReport();
            MainBrk.WindowState = FormWindowState.Maximized;
            MainBrk.Show();
            MainBrk.BringToFront();  

        }

        private void RbtnAccountMaster_Click_1(object sender, EventArgs e)
        {
            FrmAccountMaster NACN = new FrmAccountMaster();
            splitContainer1.Panel2.Controls.Clear();
            NACN.TopLevel = false;
            NACN.Parent = this.splitContainer1.Panel2;
            NACN.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(NACN);
            NACN.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(NACN.Width)) / 2), 0);
            NACN.WindowState = FormWindowState.Normal;
            NACN.StartPosition = FormStartPosition.CenterParent;
            NACN.Show();
            NACN.BringToFront();
        }

        private void RbtncustReceipt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Receipt", "Tbl_ReceiptHd", "Reports\\Receipt.rpt", "ReceiptNo", "Receipt No", "Reports\\Receipt.rpt", "ReceiptDate", "Receipt Date", 0, "ReceiptDate", 0, 0, 0, "", "", "", "", 0, "Receipt", 1, "AccountYear");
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

        private void Rbtnpayamentrpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Payment", "Tbl_PaymentHd", "Reports\\Payment.rpt", "PaymentNo", "Payment No", "Reports\\Payment.rpt", "PaymentDate", "Payment Date", 0, "PaymentDate", 0, 0, 0, "", "", "", "", 0, "Payment", 1, "AccountYear");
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

        private void RbtnPurchaseRegisterGST_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 3;
            FrmRegisterReport MainBrk = new FrmRegisterReport();
            MainBrk.WindowState = FormWindowState.Maximized;
            MainBrk.Show();
            MainBrk.BringToFront();   
        }

        private void RbtnDebitInvoiceNote_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("DNoteInvoice", "Tbl_DebitNoteHt", "Reports\\debiltNoteInvoice.rpt", "SupplierCode", "Customer Code", "Reports\\debiltNoteInvoice.rpt", "", "", 0, "DebitNoteDate", 0, 1, 0, "DebitNoteNo", "DebitNote No", "", "", 0, "Debit Note Invoice", 1, "AccountYear");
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

        private void RbtnReceiptrpt_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 4;
            FrmRegisterReport MainBrk = new FrmRegisterReport();
            MainBrk.WindowState = FormWindowState.Maximized;
            MainBrk.Show();
            MainBrk.BringToFront();
        }

        private void RbtnOutSatndingRemaineder_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("OutStandingRemainder", "ReceiptPending", "Reports\\OutStandingRemainder.rpt", "CustomerCode", "Customer Code", "Reports\\OutStandingRemainder.rpt",
                "CustomerName", "", 0, "Customer Name", 0, 0, 0, "", "", "", "", 0, "Out Standing Remainder", 1, "");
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

        private void RbtnSCIn_Click(object sender, EventArgs e)
        {
            MdlAuto.ScInComing = 1;
            SC_IncomingGST SCINGST = new SC_IncomingGST();
            splitContainer1.Panel2.Controls.Clear();
            SCINGST.TopLevel = false;
            SCINGST.Parent = this.splitContainer1.Panel2;
            SCINGST.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCINGST);
            SCINGST.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCINGST.Width)) / 2), 0);
            SCINGST.WindowState = FormWindowState.Normal;
            SCINGST.StartPosition = FormStartPosition.CenterParent;
            SCINGST.Show();
            SCINGST.BringToFront();

        }

        

        private void RSplGSTREturns_Click(object sender, EventArgs e)
        {

        }

        private void Rbtnoutward_Click(object sender, EventArgs e)
        {
            MdlAuto.ScInComing = 2;
            SC_IncomingGST SCINGST = new SC_IncomingGST();
            SCINGST.WindowState = FormWindowState.Maximized;
            SCINGST.Show();
            SCINGST.BringToFront();  
     
        }

        private void RbtnReceiptSumaryReport_Click(object sender, EventArgs e)
        {
            MdlAuto.ScInComing = 1;
            ReceiptSummary ReceiptSummary = new ReceiptSummary();
            splitContainer1.Panel2.Controls.Clear();
            ReceiptSummary.TopLevel = false;
            ReceiptSummary.Parent = this.splitContainer1.Panel2;
            ReceiptSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ReceiptSummary);
            ReceiptSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ReceiptSummary.Width)) / 2), 0);
            ReceiptSummary.WindowState = FormWindowState.Normal;
            ReceiptSummary.StartPosition = FormStartPosition.CenterParent;
            ReceiptSummary.Show();
            ReceiptSummary.BringToFront();
        }

        private void RbtnSupGrnSummary_Click(object sender, EventArgs e)
        {
            MdlAuto.ScInComing = 1;
            FrmSupplierGrnSummary GrnSummary = new FrmSupplierGrnSummary();
            splitContainer1.Panel2.Controls.Clear();
            GrnSummary.TopLevel = false;
            GrnSummary.Parent = this.splitContainer1.Panel2;
            GrnSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GrnSummary);
            GrnSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GrnSummary.Width)) / 2), 0);
            GrnSummary.WindowState = FormWindowState.Normal;
            GrnSummary.StartPosition = FormStartPosition.CenterParent;
            GrnSummary.Show();
            GrnSummary.BringToFront();
        }

        private void RbnNonAccPurchaseBill_Click(object sender, EventArgs e)
        {
            FrmNonAccountsPurchesBillEntryGST PurchesBillEntry = new FrmNonAccountsPurchesBillEntryGST();
            splitContainer1.Panel2.Controls.Clear();
            PurchesBillEntry.TopLevel = false;
            PurchesBillEntry.Parent = this.splitContainer1.Panel2;
            PurchesBillEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchesBillEntry);
            PurchesBillEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchesBillEntry.Width)) / 2), 0);
            PurchesBillEntry.WindowState = FormWindowState.Normal;
            PurchesBillEntry.StartPosition = FormStartPosition.CenterParent;
            PurchesBillEntry.Show();
            PurchesBillEntry.BringToFront();
        }

        private void RbnNonAccPurchaseBillApproval_Click(object sender, EventArgs e)
        {
            FrmNonAccountsPurchaseBillApproval PurchesBillEntry = new FrmNonAccountsPurchaseBillApproval();
            splitContainer1.Panel2.Controls.Clear();
            PurchesBillEntry.TopLevel = false;
            PurchesBillEntry.Parent = this.splitContainer1.Panel2;
            PurchesBillEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchesBillEntry);
            PurchesBillEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchesBillEntry.Width)) / 2), 0);
            PurchesBillEntry.WindowState = FormWindowState.Normal;
            PurchesBillEntry.StartPosition = FormStartPosition.CenterParent;
            PurchesBillEntry.Show();
            PurchesBillEntry.BringToFront();
        }

        private void RbtnOutstandingAgeing_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("OutStandingAgeing", "ReceiptPending", "Reports\\OutstandingAgeing.rpt", "CustomerCode", "Customer Code", "Reports\\OutstandingAgeing.rpt",
                "CustomerName", "", 0, "Customer Name", 0, 0, 0, "", "", "", "", 0, "Out Standing Ageing", 1, "");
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

        private void RbtnAccCategory_Click(object sender, EventArgs e)
        {
            AccountCategory AccountCat = new AccountCategory();
            splitContainer1.Panel2.Controls.Clear();
            AccountCat.TopLevel = false;
            AccountCat.Parent = this.splitContainer1.Panel2;
            AccountCat.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AccountCat);
            AccountCat.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AccountCat.Width)) / 2), 0);
            AccountCat.WindowState = FormWindowState.Normal;
            AccountCat.StartPosition = FormStartPosition.CenterParent;
            AccountCat.Show();
            AccountCat.BringToFront();
        }

        private void RbtnGroupHeader_Click_1(object sender, EventArgs e)
        {
            GroupHeader GroupHead = new GroupHeader();
            splitContainer1.Panel2.Controls.Clear();
            GroupHead.TopLevel = false;
            GroupHead.Parent = this.splitContainer1.Panel2;
            GroupHead.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GroupHead);
            GroupHead.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GroupHead.Width)) / 2), 0);
            GroupHead.WindowState = FormWindowState.Normal;
            GroupHead.StartPosition = FormStartPosition.CenterParent;
            GroupHead.Show();
            GroupHead.BringToFront();
        }

        private void RbtnSpOutstanding_Click(object sender, EventArgs e)
        {

        }
        
    }
}
