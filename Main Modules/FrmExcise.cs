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
    public partial class FrmExcise : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();

        AccountCategory AccountCat = new AccountCategory();
        GroupHeader GroupHead = new GroupHeader();
        FrmCustomerReceipt CustomerReceipt = new FrmCustomerReceipt();
        FrmBankReceipt BankReceipt = new FrmBankReceipt();
        FrmCashReceipts CashReceipt = new FrmCashReceipts();
        FrmPurchesBillEntry PurchesBillEntry = new FrmPurchesBillEntry();
        FrmCashPayments CashPayment = new FrmCashPayments();
        FrmCreditNote CreditNotes = new FrmCreditNote();
        FrmDebitNote DebitNotes = new FrmDebitNote();
        FrmSupplierPayment SupplierPayment = new FrmSupplierPayment();
        FrmJournal Journal = new FrmJournal();
        FrmContraEntry ContraEntry = new FrmContraEntry();
        FrmSubGroup SubGroup = new FrmSubGroup();
        FrmAccountMaster AccountMaster = new FrmAccountMaster();
        FrmCashBank CashMaster = new FrmCashBank();
        FrmAccountLedger accountledger = new FrmAccountLedger();
        FrmBankPayments BankPayments = new FrmBankPayments();
        
        FrmReconciliation Reconciliation = new FrmReconciliation();
        FrmChangeSubGroup ChangeSubGroup = new FrmChangeSubGroup();
        FrmBankAccount BankMaster = new FrmBankAccount();
        FrmMISBRS MISBRS = new FrmMISBRS();
        FrmSystemJV SystemJV = new FrmSystemJV();
        FrmVatArrival VATARRIVAL = new FrmVatArrival();
        FrmLoanExemption LoanExemption = new FrmLoanExemption();
        FrmTdsPaymentVoucher TdsPaymentVoucher = new FrmTdsPaymentVoucher();
        FrmServiceTaxPayment ServiceTaxPayment = new FrmServiceTaxPayment();
        FrmAuditBalanceSheet AuditBalanceSheet = new FrmAuditBalanceSheet();
        FrmCheckBookDetails CheckBookDetails = new FrmCheckBookDetails();
        FrmBankintcalc Bankintcalc = new FrmBankintcalc();
        FrmDepreciation Depreciation = new FrmDepreciation();
        FrmDepreciationMap DepreciationMap = new FrmDepreciationMap();
        FrmSupplierPaymentAdvise SupplierPay = new FrmSupplierPaymentAdvise();
        FrmFinalSettlement FinalSettlement = new FrmFinalSettlement();
        FrmIncomeTax IncomeTax = new FrmIncomeTax();
        FrmEmployeeIncomeTax EmployeeIncomeTax = new FrmEmployeeIncomeTax();
        FrmCostCenter CostCenter = new FrmCostCenter();
        FrmCostCategory CostCategory = new FrmCostCategory();

        FrmScheduleDetails Schedule = new FrmScheduleDetails();
        FrmState State = new FrmState();
        FrmServiceTaxAbatement SertaxAbate = new FrmServiceTaxAbatement();
        FrmTDSCategory TDS = new FrmTDSCategory();
        FrmTDS TDSMaster = new FrmTDS();
        FrmLocation LocationMaster = new FrmLocation();
        FrmExpenseJournal ExpJournal = new FrmExpenseJournal();
        FrmTaxGroup TaxGroup = new FrmTaxGroup();
        FrmTaxMaster TaxMasterNew = new FrmTaxMaster();
        FrmGenJournal GeneralJournal = new FrmGenJournal();
        FrmPurchesBillEntryCap PurchBillCapital = new FrmPurchesBillEntryCap();
        FrmEmployeeITDetails EmployeeIT = new FrmEmployeeITDetails();
        FrmRepNew RepNew = new FrmRepNew();

        FrmRG23APartII RG23A = new FrmRG23APartII();
        FrmAnnexureI AnnexureI = new FrmAnnexureI();
        FrmAnnexureII AnnexureII = new FrmAnnexureII();
        FrmRG23AI RG23AI = new FrmRG23AI();
        FrmRG23C RG23C = new FrmRG23C();
        FrmPLA PLA = new FrmPLA();

        public FrmExcise()
        {
            InitializeComponent();
        }

        private void ControlsMin()
        {
            EmployeeIT.Hide();
            AccountCat.Hide();
            GroupHead.Hide();
            CustomerReceipt.Hide();
            BankReceipt.Hide();
            CashReceipt.Hide();
            PurchesBillEntry.Hide();
            CashPayment.Hide();
            CreditNotes.Hide();
            DebitNotes.Hide();
            SupplierPayment.Hide();
            Journal.Hide();
            ContraEntry.Hide();
            SubGroup.Hide();
            AccountMaster.Hide();
            CashMaster.Hide();
            accountledger.Hide();
            BankPayments.Hide();
            Reconciliation.Hide();
            ChangeSubGroup.Hide();
            BankMaster.Hide();
            //Reports.Hide();
            TdsPaymentVoucher.Hide();
            LoanExemption.Hide();
            ServiceTaxPayment.Hide();
            AuditBalanceSheet.Hide();
            Bankintcalc.Hide();
            Depreciation.Hide();
            CheckBookDetails.Hide();
            DepreciationMap.Hide();
            IncomeTax.Hide();
            EmployeeIncomeTax.Hide();
            CostCenter.Hide();
            CostCategory.Hide();
            LocationMaster.Hide();
            ExpJournal.Hide();
            TaxGroup.Hide();
            TaxMasterNew.Hide();
            PurchBillCapital.Hide();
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
                        if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) ;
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
            this.Text = "GST Taxation -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnAccounts.Height - 8);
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
                    }
                    else if (RbnAccounts.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnAccounts.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    if (RbnAccounts.Tabs[i].Groups[0].Items[j].Name == "ribbonSplitButton1")
                    {
                        SW.SplitbuttonVisibleFalse(ribbonSplitButton1);
                    }

                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Excise", "");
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
            ControlsMin();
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
            ControlsMin();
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

        private void RbtnIncomeTax_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            IncomeTax.TopLevel = false;
            IncomeTax.Parent = this.splitContainer1.Panel2;
            IncomeTax.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IncomeTax);
            IncomeTax.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IncomeTax.Width)) / 2), 0);
            IncomeTax.WindowState = FormWindowState.Normal;
            IncomeTax.StartPosition = FormStartPosition.CenterParent;
            IncomeTax.Show();
            IncomeTax.BringToFront();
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
            ControlsMin();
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
            ControlsMin();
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
            ControlsMin();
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
            ControlsMin();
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

        private void RmbtnExpenseJournal_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ExpJournal.TopLevel = false;
            ExpJournal.Parent = this.splitContainer1.Panel2;
            ExpJournal.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ExpJournal);
            ExpJournal.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ExpJournal.Width)) / 2), 0);
            ExpJournal.WindowState = FormWindowState.Normal;
            ExpJournal.StartPosition = FormStartPosition.CenterParent;
            ExpJournal.Show();
            ExpJournal.BringToFront();
        }

        private void RmbtnGeneralJournal_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GeneralJournal.TopLevel = false;
            GeneralJournal.Parent = this.splitContainer1.Panel2;
            GeneralJournal.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GeneralJournal);
            GeneralJournal.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GeneralJournal.Width)) / 2), 0);
            GeneralJournal.WindowState = FormWindowState.Normal;
            GeneralJournal.StartPosition = FormStartPosition.CenterParent;
            GeneralJournal.Show();
            GeneralJournal.BringToFront();
        }

        private void RmbtnAssetJournal_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PurchBillCapital.TopLevel = false;
            PurchBillCapital.Parent = this.splitContainer1.Panel2;
            PurchBillCapital.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PurchBillCapital);
            PurchBillCapital.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PurchBillCapital.Width)) / 2), 0);
            PurchBillCapital.WindowState = FormWindowState.Normal;
            PurchBillCapital.StartPosition = FormStartPosition.CenterParent;
            PurchBillCapital.Show();
            PurchBillCapital.BringToFront();
        }

        private void RmbtnJournal_Click(object sender, EventArgs e)
        {
            ControlsMin();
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
            ControlsMin();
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
            ControlsMin();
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

        private void RbtnPayrollFromJV_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SystemJV.TopLevel = false;
            SystemJV.Parent = this.splitContainer1.Panel2;
            SystemJV.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SystemJV);
            SystemJV.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SystemJV.Width)) / 2), 0);
            SystemJV.WindowState = FormWindowState.Normal;
            SystemJV.StartPosition = FormStartPosition.CenterParent;
            SystemJV.Show();
            SystemJV.BringToFront();
        }

        private void RbtnPayrollPlanning_Click(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            EmployeeIT.TopLevel = false;
            EmployeeIT.Parent = this.splitContainer1.Panel2;
            EmployeeIT.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(EmployeeIT);
            EmployeeIT.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(EmployeeIT.Width)) / 2), 0);
            EmployeeIT.WindowState = FormWindowState.Normal;
            EmployeeIT.StartPosition = FormStartPosition.CenterParent;
            EmployeeIT.Show();
            EmployeeIT.BringToFront();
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
            ReportAssign("RptTrailBalsOpen", "Tbl_TrailBalance", "Reports\\TrailBalanceGrp.rpt", "Particulars", "Particulars", "Reports\\TrailBalanceGrp.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Trail Balance", 1, "");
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
            ReportAssign("RptTrailBals", "Tbl_TrailBalance", "Reports\\TrailBalanceGrp.rpt", "Particulars", "Particulars", "Reports\\TrailBalanceGrp.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Trail Balance", 1, "AccountYear");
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
            splitContainer1.Panel2.Controls.Clear();
            accountledger.TopLevel = false;
            accountledger.Parent = this.splitContainer1.Panel2;
            accountledger.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(accountledger);
            accountledger.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(accountledger.Width)) / 2), 0);
            accountledger.WindowState = FormWindowState.Normal;
            accountledger.StartPosition = FormStartPosition.CenterParent;
            accountledger.Show();
            accountledger.BringToFront();
        }

        private void RmbtnLedgerDetail_Click(object sender, EventArgs e)
        {
            FrmLedger trialbal = new FrmLedger();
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

        private void RmbtnBankPaymentReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("Bankpayment", "Tbl_BankPaymentHt", "Reports\\BankPayment.rpt", "VoucherNo", "Voucher No", "Reports\\BankPayment.rpt", "VoucherDate", "Voucher Date", 0, "VoucherDate", 0, 0, 0, "", "", "", "", 0, "Bank payment", 1, "AccountYear");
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

        private void RmbtnBankReceiptReport_Click(object sender, EventArgs e)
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

        private void RmbtnCashReceiptReport_Click(object sender, EventArgs e)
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
            ReportAssign("GenJournal", "Tbl_GeneralJournalHd", "Reports\\GenJournal.rpt", "VocherNo", "Voucher No", "Reports\\GenJournal.rpt", "VocherDate", "Voucher Date", 0, "VocherDate", 0, 0, 0, "", "", "", "", 0, "Gen Journal", 1, "AccountYear");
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

        private void RbtnPurchaseBillReport_Click(object sender, EventArgs e)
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

        private void RbtnBalanceSheetReport_Click(object sender, EventArgs e)
        {
            FrmAuditBalanceSheet trialbal = new FrmAuditBalanceSheet();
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

        private void RbnBtnRG1_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBtnVatArrival_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            VATARRIVAL.TopLevel = false;
            VATARRIVAL.Parent = this.splitContainer1.Panel2;
            VATARRIVAL.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(VATARRIVAL);
            VATARRIVAL.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(VATARRIVAL.Width)) / 2), 0);
            VATARRIVAL.WindowState = FormWindowState.Normal;
            VATARRIVAL.StartPosition = FormStartPosition.CenterParent;
            VATARRIVAL.Show();
            VATARRIVAL.BringToFront();
        }

        private void RbnBtnAnnexure_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AnnexureI.TopLevel = false;
            AnnexureI.Parent = this.splitContainer1.Panel2;
            AnnexureI.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AnnexureI);
            AnnexureI.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AnnexureI.Width)) / 2), 0);
            AnnexureI.WindowState = FormWindowState.Normal;
            AnnexureI.StartPosition = FormStartPosition.CenterParent;
            AnnexureI.Show();
            AnnexureI.BringToFront(); 
        }

        private void RbnBtnAnnexure2_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            AnnexureII.TopLevel = false;
            AnnexureII.Parent = this.splitContainer1.Panel2;
            AnnexureII.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(AnnexureII);
            AnnexureII.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(AnnexureII.Width)) / 2), 0);
            AnnexureII.WindowState = FormWindowState.Normal;
            AnnexureII.StartPosition = FormStartPosition.CenterParent;
            AnnexureII.Show();
            AnnexureII.BringToFront(); 
        }

        private void RbnBtnRG23AII_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RG23A.TopLevel = false;
            RG23A.Parent = this.splitContainer1.Panel2;
            RG23A.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RG23A);
            RG23A.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RG23A.Width)) / 2), 0);
            RG23A.WindowState = FormWindowState.Normal;
            RG23A.StartPosition = FormStartPosition.CenterParent;
            RG23A.Show();
            RG23A.BringToFront();
        }

        private void RbnBtnCstPurchase_Click(object sender, EventArgs e)
        {

           

        }

        private void rbnbtnAnnexureI_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("AnnI", "ViwAnnexureI", "Reports\\AnnI.rpt", "", "", "Reports\\AnnI.rpt", "vatdate", "Date", 0, "BillDate", 0, 0, 0, "", "", "", "", 0, "Annexure I", 1, "BillYear");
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

        private void rbnbtnAnnexureII_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("AnnII", "ViwAnnexureII", "Reports\\AnnII.rpt", "", "", "Reports\\AnnII.rpt", "vatdate", "Date", 0, "InvoiceDate", 0, 0, 0, "", "", "", "", 0, "Annexure II", 1, "InvYear");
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

        private void RbnBtnCstPurchase_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CSTpurchase", "ViwPurchaseBill", "Reports\\Annexure_IA.rpt", "BillNo", "Bill No", "Reports\\Annexure_IA.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "CST Purchase (Annexure-IA)", 1);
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

        private void rbnbtnRg23AI_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RG23AI.TopLevel = false;
            RG23AI.Parent = this.splitContainer1.Panel2;
            RG23AI.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RG23AI);
            RG23AI.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RG23AI.Width)) / 2), 0);
            RG23AI.WindowState = FormWindowState.Normal;
            RG23AI.StartPosition = FormStartPosition.CenterParent;
            RG23AI.Show();
            RG23AI.BringToFront();
        }

        private void rbnbtnRG23C_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RG23C.TopLevel = false;
            RG23C.Parent = this.splitContainer1.Panel2;
            RG23C.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RG23C);
            RG23C.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RG23C.Width)) / 2), 0);
            RG23C.WindowState = FormWindowState.Normal;
            RG23C.StartPosition = FormStartPosition.CenterParent;
            RG23C.Show();
            RG23C.BringToFront();
        }

        private void RbnbtnPLA_Click(object sender, EventArgs e)
        {
            ControlsMin();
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

        private void RbnBtnRG1_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RG1", "QRG23", "Reports\\stkreg.rpt", "ProductCode", "Product Code", "Reports\\stkreg.rpt", "InvoiceDate", "Invoice Date", 0, "InvoiceDate", 0, 0, 0, "", "", "", "", 0, "RG 1", 0, "");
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

        private void RBNBtnER1_Click(object sender, EventArgs e)
        {
            FrmER1 ER1 = new FrmER1();
            splitContainer1.Panel2.Controls.Clear();
            ER1.TopLevel = false;
            ER1.Parent = this.splitContainer1.Panel2;
            ER1.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ER1);
            ER1.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ER1.Width)) / 2), 0);
            ER1.WindowState = FormWindowState.Normal;
            ER1.StartPosition = FormStartPosition.CenterParent;
            ER1.Show();
            ER1.BringToFront();
        }

        private void RBNBTNRG23CII_Click(object sender, EventArgs e)
        {
            FrmRG23CII RG23CII = new FrmRG23CII();
            splitContainer1.Panel2.Controls.Clear();
            RG23CII.TopLevel = false;
            RG23CII.Parent = this.splitContainer1.Panel2;
            RG23CII.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RG23CII);
            RG23CII.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RG23CII.Width)) / 2), 0);
            RG23CII.WindowState = FormWindowState.Normal;
            RG23CII.StartPosition = FormStartPosition.CenterParent;
            RG23CII.Show();
            RG23CII.BringToFront();
        }

        private void rg1screenreport_Click(object sender, EventArgs e)
        {
            RG1ConsolidatedReport RG23CII = new RG1ConsolidatedReport();
            splitContainer1.Panel2.Controls.Clear();
            RG23CII.TopLevel = false;
            RG23CII.Parent = this.splitContainer1.Panel2;
            RG23CII.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RG23CII);
            RG23CII.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RG23CII.Width)) / 2), 0);
            RG23CII.WindowState = FormWindowState.Normal;
            RG23CII.StartPosition = FormStartPosition.CenterParent;
            RG23CII.Show();
            RG23CII.BringToFront();
        }

        private void RbtnAnnuxure3_Click(object sender, EventArgs e)
        {
            FrmAnnexure3 Annexure3 = new FrmAnnexure3();
            splitContainer1.Panel2.Controls.Clear();
            Annexure3.TopLevel = false;
            Annexure3.Parent = this.splitContainer1.Panel2;
            Annexure3.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Annexure3);
            Annexure3.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Annexure3.Width)) / 2), 0);
            Annexure3.WindowState = FormWindowState.Normal;
            Annexure3.StartPosition = FormStartPosition.CenterParent;
            Annexure3.Show();
            Annexure3.BringToFront();
        }

        private void RbtnSCIn_Click(object sender, EventArgs e)
        {
            MdlAuto.ScInComing = 1;
            SC_IncomingGST SCINGST = new SC_IncomingGST();
            SCINGST.WindowState = FormWindowState.Maximized;
            SCINGST.Show();
            SCINGST.BringToFront(); 
        }

        private void Rbtnoutward_Click(object sender, EventArgs e)
        {
            MdlAuto.ScInComing = 2;
            SC_IncomingGST SCINGST = new SC_IncomingGST();
            SCINGST.WindowState = FormWindowState.Maximized;
            SCINGST.Show();
            SCINGST.BringToFront(); 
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

        private void RbtnGSTR_Click(object sender, EventArgs e)
        {
            FrmGSTRRpt AD = new FrmGSTRRpt();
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

        private void RbtnITc_Click(object sender, EventArgs e)
        {
            ITCREPORT GSTOnlineReturns = new ITCREPORT();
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

    }
}
