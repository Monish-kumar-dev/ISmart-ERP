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
    public partial class FrmStoresMDInew : Form
    {
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        
        //**//Transaction Screens//**//
       
       // FrmMatReq MatReq = new FrmMatReq();       
        //FrmJobOrder JobOrderDetails = new FrmJobOrder();
        //FrmJobCard JobCard = new FrmJobCard();     
        FrmRepNew RepNew = new FrmRepNew();
        FrmReport Report = new FrmReport();
       
        //**//Reports Screens//**// 
      
        FrmGRNSummary  GRNSummary = new FrmGRNSummary();
     
        //FrmItemStockTrns ItemStock = new FrmItemStockTrns();
      
        public FrmStoresMDInew()
        {
            InitializeComponent();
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
            //OpenStock.Hide();
            //SupplierGrn.Hide();
           // MatIssue.Hide();
          //  MatReq.Hide();
            //RetDC.Hide();
            //Inward.Hide();
            RepNew.Hide();
            //JobOrderDetails.Hide();
            //JobCard.Hide();
           // GateInward.Hide();
            //RetGRN.Hide();
            Report.Hide();
           // StoreInward.Hide();
            //SCDC.Hide();
            //CustomerGrn.Hide();
            //SCGrn.Hide();
            //GeneralMatIss.Hide();
            //StoreInward.Hide();
            //GrnPend.Hide();
            //RejStock.Hide();
           // StoreInward.Hide();
           // SCGrnPend.Hide();
            //POvsGrnpend.Hide();
           // Openjob.Hide();
           // SCDCSummaryRpt.Hide();
            //SCGRNSummaryRpt.Hide();
            //ItemStock.Hide();
            //StockLedger.Hide();
            //ItemStkRecon.Hide();
            //FinalStkRecon.Hide();
            //FrmStockOutward.Hide();
            //FrmSTInwardNote.Hide();
            //FrmFgStockLedger.Hide();
            //GateOutward.Hide();
            //SCDCPnd.Hide();
            //ScRecon.Hide();
            //PartRecon.Hide();
            //SCOpenStock.Hide();
            //StockStatement.Hide();
            //Gateinwardsummaryrpt.Hide();
            //ReworkMatIssue.Hide();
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
                for (int i = 0; i <= RbnStores.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnStores.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))  
                        {
                            try
                            {
                                string name = RbnStores.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnStores.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception Ex)
                            {
                               // MessageBox.Show(Ex.ToString());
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
        private void FrmStoresMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Stores -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnStores .Height-8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblVer.Text =MdlAuto.ini_Version;
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
            //String itemdetails = SW.SWGet_Name("FinalProductIssue", "Tbl_StoresSettingScreen", "FinalProductIssue", "YES");
            //if (itemdetails == "YES")
            //{
            //    RbtnFinalPrdIssue.Visible = true;
            //}
            //else
            //{
            //    RbtnFinalPrdIssue.Visible = false;
            //}
        }

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnStores.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnStores.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnStores.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnStores.Tabs[i].Groups[0].Items[j].Visible = false;
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbnSplDcReports")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbnSplDcReports);
                        //}
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnSummStock")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnSummStock);
                        }
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnPrintStock")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnPrintStock);
                        //}
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbnSplGrnReports")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbnSplGrnReports);
                        //}
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbBtnLedger")
                        {
                            SW.SplitbuttonVisibleFalse(RbBtnLedger);
                        }

                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbBtnStoresSummaryReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbBtnStoresSummaryReport);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "rbtnPendingReports")
                        {
                            SW.SplitbuttonVisibleFalse(rbtnPendingReports);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbnStock")
                        {
                            SW.SplitbuttonVisibleFalse(RbnStock);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RsbnGate")
                        {
                            SW.SplitbuttonVisibleFalse(RsbnGate);
                        }
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnSplitGenBtn")
                        //{
                        //    SW.SplitbuttonVisibleFalse(RbtnSplitGenBtn);
                        //}
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleFalse(RbtnScreenPrintReport);
                        }
                        
                        
                    }
                    else if (RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnStores.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Stores", "");
            int j;
            for (int i = 0; i <= RbnStores.Tabs.Count - 1; i++)
            {

                for (j = 0; j <= RbnStores.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnStores.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnStores.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbnSplDcReports")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbnSplDcReports, Dt);
                        //}
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnSummStock")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSummStock, Dt);
                        }
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnPrintStock")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnPrintStock, Dt);
                        //}
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbnSplGrnReports")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbnSplGrnReports, Dt);
                        //}
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbBtnLedger")
                        {
                            SW.SplitbuttonVisibleTrue(RbBtnLedger, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbBtnStoresSummaryReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbBtnStoresSummaryReport, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "rbtnPendingReports")
                        {
                            SW.SplitbuttonVisibleTrue(rbtnPendingReports, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbnStock")
                        {
                            SW.SplitbuttonVisibleTrue(RbnStock, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RsbnGate")
                        {
                            SW.SplitbuttonVisibleTrue(RsbnGate, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "Dc")
                        {
                            SW.SplitbuttonVisibleTrue(Dc, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnGrn")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnGrn, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtGenIssue")
                        {
                            SW.SplitbuttonVisibleTrue(RbtGenIssue, Dt);
                        }
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnSummStock")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnSummStock, Dt);
                        }
                        //if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnSplitGenBtn")
                        //{
                        //    SW.SplitbuttonVisibleTrue(RbtnSplitGenBtn, Dt);
                        //}
                        if (RbnStores.Tabs[i].Groups[0].Items[j].Name == "RbtnScreenPrintReport")
                        {
                            SW.SplitbuttonVisibleTrue(RbtnScreenPrintReport, Dt);
                        }
                        
                        
                        
                    }
                    else if (RbnStores.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnStores.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnStores.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }

            }
        }

        private void RepNewAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
   int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet, string Accountyear)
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
            MdlAuto.StrRptAccYear = Accountyear;
        }

        private void FrmStoresMDInew_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
                foreach (Control ReportControls in this.splitContainer1.Panel2.Controls)
                {
                    if (ReportControls.Name == "FrmRepNew")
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

        private void RbtnOpeningStock_Click(object sender, EventArgs e)
        {
            FrmStockopening OpenStock = new FrmStockopening();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            OpenStock.TopLevel = false;
            OpenStock.Parent = this.splitContainer1.Panel2;
            OpenStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(OpenStock);
            OpenStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OpenStock.Width)) / 2), 0);
            OpenStock.WindowState = FormWindowState.Normal;
            OpenStock.StartPosition = FormStartPosition.CenterParent;
            OpenStock.Show();
            OpenStock.BringToFront();
        }

        private void RbtnGateInward_Click(object sender, EventArgs e)
        {
                FrmGateInward GateInward = new FrmGateInward();
                ControlsMin();
                splitContainer1.Panel2.Controls.Clear();
                GateInward.TopLevel = false;
                GateInward.Parent = this.splitContainer1.Panel2;
                GateInward.Dock = DockStyle.None;
                splitContainer1.Panel2.Controls.Add(GateInward);
                GateInward.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GateInward.Width)) / 2), 0);
                GateInward.WindowState = FormWindowState.Normal;
                GateInward.StartPosition = FormStartPosition.CenterParent;
                GateInward.Show();
                GateInward.BringToFront();
               
        }
      
        private void RbtnSupplierGRN_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnSTNIn_Click(object sender, EventArgs e)
        {
            FrmInwardNote Inward = new FrmInwardNote();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Inward.TopLevel = false;
            Inward.Parent = this.splitContainer1.Panel2;
            Inward.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Inward);
            Inward.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Inward.Width)) / 2), 0);
            Inward.WindowState = FormWindowState.Normal;
            Inward.StartPosition = FormStartPosition.CenterParent;
            Inward.Show();
            Inward.BringToFront();
        }

        private void RbtnMaterialIssue_Click(object sender, EventArgs e)
        {
            //FrmMatIssue MatIssue = new FrmMatIssue();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //MatIssue.TopLevel = false;
            //MatIssue.Parent = this.splitContainer1.Panel2;
            //MatIssue.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(MatIssue);
            //MatIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatIssue.Width)) / 2), 0);
            //MatIssue.WindowState = FormWindowState.Normal;
            //MatIssue.StartPosition = FormStartPosition.CenterParent;
            //MatIssue.Show();
            //MatIssue.BringToFront();
        }

        private void RbtnGeneralIssue_Click(object sender, EventArgs e)
        {
            //FrmGenMatIss GeneralMatIss = new FrmGenMatIss();
            //splitContainer1.Panel2.Controls.Clear();
            //GeneralMatIss.TopLevel = false;
            //GeneralMatIss.Parent = this.splitContainer1.Panel2;
            //GeneralMatIss.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(GeneralMatIss);
            //GeneralMatIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GeneralMatIss.Width)) / 2), 0);
            //GeneralMatIss.WindowState = FormWindowState.Normal;
            //GeneralMatIss.StartPosition = FormStartPosition.CenterParent;
            //GeneralMatIss.Show();
            //GeneralMatIss.BringToFront();
        }

        private void RbtnStoresInward_Click(object sender, EventArgs e)
        {
            FrmStoreInward StoreInward = new FrmStoreInward();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StoreInward.TopLevel = false;
            StoreInward.Parent = this.splitContainer1.Panel2;
            StoreInward.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StoreInward);
            StoreInward.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StoreInward.Width)) / 2), 0);
            StoreInward.WindowState = FormWindowState.Normal;
            StoreInward.StartPosition = FormStartPosition.CenterParent;
            StoreInward.Show();
            StoreInward.BringToFront();
        }

        private void RbtnSubcontractorDC_Click(object sender, EventArgs e)
        {
            //FrmSubDc SCDC = new FrmSubDc();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //SCDC.TopLevel = false;
            //SCDC.Parent = this.splitContainer1.Panel2;
            //SCDC.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(SCDC);
            //SCDC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCDC.Width)) / 2), 0);
            //SCDC.WindowState = FormWindowState.Normal;
            //SCDC.StartPosition = FormStartPosition.CenterParent;
            //SCDC.Show();
            //SCDC.BringToFront();
        }

        private void RbtnSubcontractorGRN_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnSupplierGRNReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RepNewAssign("SupplierGRN", "Tbl_SupGrnHd", "Reports\\GRNSupplierTran.rpt", "GrnNo", "GRN No", "Reports\\GRNSupplierTran.rpt", "GrnDate", "GRN Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Goods Receipt No", 1, "AccYear");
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

        private void RbtnSupplierGRNSummaryReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnStockInwardReport_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //RepNewAssign("InwardStock", "Tbl_StockInwardNoteHd", "Reports//StockInwardRpt.rpt", "LocationCode", "Location Code", "Reports//StockInwardRpt.rpt", "StockInwardDate", "StockInward Date", 0, "StockInwardDate", 0, 1, 0, "ItemCode", "Item Code", "", "", 0, "Inward stock Details", 1, "AccYear");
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

        

        private void RbtnSubcontractorStockReport_Click(object sender, EventArgs e)
        {
          

            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SCStock", "Tbl_ScStock", "Reports//SCStockDetails.rpt", "LocationCode", "Location Code", "Reports//SCStockDetails.rpt", "ItemCode", "Item Code", 0, "", 0, 1, 0, "ScCode", "Subcontractor Code", "ItemCode", "Item Code", 0, "SubContractor Stock", 0);
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();

        }

        private void RbtnSubcontractorDCReport_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SCDC", "Tbl_ScDcHd", "Reports//SCDC.rpt", "LocationCode", "Location Code", "Reports//SCDC.rpt", "", "", 0, "DesMemoDate", 0, 1, 0, "DesMemoNo", "Dc No", "", "", 0, "Subcontractor DC", 1);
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

        private void RbtnGrnPendingReport_Click(object sender, EventArgs e)
        {
            FrmGrnPendingDetails GrnPend = new FrmGrnPendingDetails();
            splitContainer1.Panel2.Controls.Clear();
            GrnPend.TopLevel = false;
            GrnPend.Parent = this.splitContainer1.Panel2;
            GrnPend.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GrnPend);
            GrnPend.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GrnPend.Width)) / 2), 0);
            GrnPend.WindowState = FormWindowState.Normal;
            GrnPend.StartPosition = FormStartPosition.CenterParent;
            GrnPend.Show();
            GrnPend.BringToFront();
        }

        private void RbtnReturnableDCReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
           // ReportAssign("RetDC", "Tbl_RetDcHd", "Reports//RetDcTran.rpt", "LocationCode", "Location Code", "Reports//RetDcTran.rpt", "", "", 0, "DcDate", 0, 1, 0, "DcNo", "Dc No", "", "", 0, "Returnable DC", 1);
            ReportAssign("RetDC", "Tbl_RetDcHd", "Reports//ReturnableDC.rpt", "LocationCode", "Location Code", "Reports//ReturnableDC.rpt", "", "", 0, "DcDate", 0, 1, 0, "DcNo", "Dc No", "", "", 0, "Returnable DC", 1);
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

        private void RbtnStockDetailsReport_Click(object sender, EventArgs e)
        {
            //FrmStockDetails RejStock = new FrmStockDetails();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //RejStock.TopLevel = false;
            //RejStock.Parent = this.splitContainer1.Panel2;
            //RejStock.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RejStock);
            //RejStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RejStock.Width)) / 2), 0);
            //RejStock.WindowState = FormWindowState.Normal;
            //RejStock.StartPosition = FormStartPosition.CenterParent;
            //RejStock.Show();
            //RejStock.BringToFront();
        }

        private void RbtnSubcontractorGRNReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SubGrn", "Tbl_SCGrnHd", "Reports\\SubGrn.rpt", "SCGrnNo", "SubGrn No", "Reports\\SubGrn.rpt", "SCGrnDate", "SubGrn Date", 0, "SCGrnDate", 0, 0, 0, "", "", "", "", 0, "SubGrn", 1);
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

        private void RbtnSubcontractorGRNPendingReport_Click(object sender, EventArgs e)
        {
           
        }

       

        private void RbnBtnIssueStock_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("IssueStock", "Tbl_ItemIssueStock", "Reports//IssueStock.rpt", "LocationCode", "Location Code", "Reports//IssueStock.rpt", "LocationName", "Location Name", 0, "", 0, 1, 0, "ItemCode", "Item Code", "", "", 0, "Issue stock Details", 0);
            //Report.MdiParent = this;
            //Report.TopLevel = false;
            //Report.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(Report);
            //Report.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            //Report.WindowState = FormWindowState.Normal;
            //Report.Show();
            //Report.BringToFront();
            //Report.FormActivated();
        }

        private void RbnBtnOverallStockValue_Click(object sender, EventArgs e)
        {

            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //OverAllStock.TopLevel = false;
            //OverAllStock.Parent = this.splitContainer1.Panel2;
            //OverAllStock.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(OverAllStock);
            //OverAllStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(OverAllStock.Width)) / 2), 0);
            //OverAllStock.WindowState = FormWindowState.Normal;
            //OverAllStock.StartPosition = FormStartPosition.CenterParent;
            //OverAllStock.Show();
            //OverAllStock.BringToFront();

            FrmItemStockTracking ItemStock = new FrmItemStockTracking();
            splitContainer1.Panel2.Controls.Clear();
            ItemStock.TopLevel = false;
            ItemStock.Parent = this.splitContainer1.Panel2;
            ItemStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemStock);
            ItemStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemStock.Width)) / 2), 0);
            ItemStock.WindowState = FormWindowState.Normal;
            ItemStock.StartPosition = FormStartPosition.CenterParent;
            ItemStock.Show();
            ItemStock.BringToFront();

        }

        private void RbnBtnMatIss_Click(object sender, EventArgs e)
        {
        }

        private void RbnBtnFormJJ_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            ////ReportAssign("SCDC", "Tbl_ScDcHd", "Reports//FormJJ.rpt", "LocationCode", "Location Code", "Reports//FormJJ.rpt", "", "", 0, "DesMemoDate", 0, 1, 0, "DesMemoNo", "Dc No", "", "", 0, "Form JJ", 1);
            //ReportAssign("JJ", "Tbl_ScDcHd", "Reports//FormJJ.rpt", "LocationCode", "Location Code", "Reports//FormJJ.rpt", "", "", 0, "DesMemoDate", 0, 1, 0, "DesMemoNo", "Dc No", "", "", 0, "Form JJ", 1);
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

        private void RBNBtnGRNSummary_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GRNSummary.TopLevel = false;
            GRNSummary.Parent = this.splitContainer1.Panel2;
            GRNSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GRNSummary);
            GRNSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GRNSummary.Width)) / 2), 0);
            GRNSummary.WindowState = FormWindowState.Normal;
            GRNSummary.StartPosition = FormStartPosition.CenterParent;
            GRNSummary.Show();
            GRNSummary.BringToFront();
        }

        private void RbBtnPoVsGrnPnding_Click(object sender, EventArgs e)
        {
            

        }

        private void RbBtnItemLedger_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //RepNewAssign("ItemLedger","Tbl_ItemLedger","Reports//ItemLedger.rpt","LocationCode", "Location Code", "Reports//ItemLedger.rpt", "LocationName", "Location Name", 0, "TransDate", 1, 1, 0, "ItemCode", "Item Code", "", "", 0, "Item Ledger Details", 1,"");
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();

            FrmStockLedgerDetails StockLedger = new FrmStockLedgerDetails();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockLedger.TopLevel = false;
            StockLedger.Parent = this.splitContainer1.Panel2;
            StockLedger.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockLedger);
            StockLedger.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockLedger.Width)) / 2), 0);
            StockLedger.WindowState = FormWindowState.Normal;
            StockLedger.StartPosition = FormStartPosition.CenterParent;
            StockLedger.Show();
            StockLedger.BringToFront();


        }

        private void RbBtnJobCardOpen_Click(object sender, EventArgs e)
        {
            FrmOpenJob Openjob = new FrmOpenJob();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Openjob.TopLevel = false;
            Openjob.Parent = this.splitContainer1.Panel2;
            Openjob.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Openjob);
            Openjob.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Openjob.Width)) / 2), 0);
            Openjob.WindowState = FormWindowState.Normal;
            Openjob.StartPosition = FormStartPosition.CenterParent;
            Openjob.Show();
            Openjob.BringToFront();

        }

        private void RbBtnPartLedger_Click(object sender, EventArgs e)
        {


            ControlsMin();
            FrmFgLedger FGLedger = new FrmFgLedger();
            splitContainer1.Panel2.Controls.Clear();
            FGLedger.TopLevel = false;
            FGLedger.Parent = this.splitContainer1.Panel2;
            FGLedger.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FGLedger);
            FGLedger.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FGLedger.Width)) / 2), 0);
            FGLedger.WindowState = FormWindowState.Normal;
            FGLedger.StartPosition = FormStartPosition.CenterParent;
            FGLedger.Show();
            FGLedger.BringToFront();


        }

        private void RbBtnScLedger_Click(object sender, EventArgs e)
        {
            FrmSCLedger SCLedger = new FrmSCLedger();
            ControlsMin();           
            splitContainer1.Panel2.Controls.Clear();
            SCLedger.TopLevel = false;
            SCLedger.Parent = this.splitContainer1.Panel2;
            SCLedger.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCLedger);
            SCLedger.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCLedger.Width)) / 2), 0);
            SCLedger.WindowState = FormWindowState.Normal;
            SCLedger.StartPosition = FormStartPosition.CenterParent;
            SCLedger.Show();
            SCLedger.BringToFront();

        }

        private void RbtnStockJournal_Click(object sender, EventArgs e)
        {

            SWOTCommon Con = new SWOTCommon();
            String Temp = "";
            Temp = Con.SWGetTblFldExa("IUpdate", "Tbl_UserMenuDetailsSales", "Parent", "StockJournal", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "0")
            {
                MessageBox.Show("USer Rights Not Allowed");
                return;

            }

            FrmStockJournal StockJournal = new FrmStockJournal();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockJournal.TopLevel = false;
            StockJournal.Parent = this.splitContainer1.Panel2;
            StockJournal.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockJournal);
            StockJournal.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockJournal.Width)) / 2), 0);
            StockJournal.WindowState = FormWindowState.Normal;
            StockJournal.StartPosition = FormStartPosition.CenterParent;
            StockJournal.Show();
            StockJournal.BringToFront();
        }

        private void RbBtnSCDcSummary_Click(object sender, EventArgs e)
        {
            FrmSCDCSummaryRpt SCDCSummaryRpt = new FrmSCDCSummaryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCDCSummaryRpt.TopLevel = false;
            SCDCSummaryRpt.Parent = this.splitContainer1.Panel2;
            SCDCSummaryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCDCSummaryRpt);
            SCDCSummaryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCDCSummaryRpt.Width)) / 2), 0);
            SCDCSummaryRpt.WindowState = FormWindowState.Normal;
            SCDCSummaryRpt.StartPosition = FormStartPosition.CenterParent;
            SCDCSummaryRpt.Show();
            SCDCSummaryRpt.BringToFront();
        }

        private void RbBtnScGrnSummary_Click(object sender, EventArgs e)
        {

            FrmSCGRNSummaryRpt SCGRNSummaryRpt = new FrmSCGRNSummaryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCGRNSummaryRpt.TopLevel = false;
            SCGRNSummaryRpt.Parent = this.splitContainer1.Panel2;
            SCGRNSummaryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCGRNSummaryRpt);
            SCGRNSummaryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCGRNSummaryRpt.Width)) / 2), 0);
            SCGRNSummaryRpt.WindowState = FormWindowState.Normal;
            SCGRNSummaryRpt.StartPosition = FormStartPosition.CenterParent;
            SCGRNSummaryRpt.Show();
            SCGRNSummaryRpt.BringToFront();

        }

        private void RbBtnSupplierGrnSummary_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GRNSummary.TopLevel = false;
            GRNSummary.Parent = this.splitContainer1.Panel2;
            GRNSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GRNSummary);
            GRNSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GRNSummary.Width)) / 2), 0);
            GRNSummary.WindowState = FormWindowState.Normal;
            GRNSummary.StartPosition = FormStartPosition.CenterParent;
            GRNSummary.Show();
            GRNSummary.BringToFront();
        }

        private void rbnGateInwardPending_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //RepNewAssign("GrnPendGateInward", "ViwPndGateIneard", "Reports//GRNPendGateInward.rpt", "VendorCode", "Vendor Code", "Reports//GRNPendGateInward.rpt", "", "", 0, "InwardDate", 0, 0, 0, "", "", "", "", 0, "GRN Pending Gate Inward", 1, "");
            //RepNew.MdiParent = this;
            //RepNew.TopLevel = false;
            //RepNew.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RepNew);
            //RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            //RepNew.WindowState = FormWindowState.Normal;
            //RepNew.Show();
            //RepNew.BringToFront();
            //RepNew.FormActivated();
            FrmGRNGateInwardPendRpt GRNGateInwardPend = new FrmGRNGateInwardPendRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GRNGateInwardPend.TopLevel = false;
            GRNGateInwardPend.Parent = this.splitContainer1.Panel2;
            GRNGateInwardPend.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GRNGateInwardPend);
            GRNGateInwardPend.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GRNGateInwardPend.Width)) / 2), 0);
            GRNGateInwardPend.WindowState = FormWindowState.Normal;
            GRNGateInwardPend.Show();
            GRNGateInwardPend.BringToFront();

        }

        private void RbtnSupplierGrnSummary_Click(object sender, EventArgs e)
        {
           
        }

        private void RBtnSCGrnPendingReport_Click(object sender, EventArgs e)
        {
            SubContractorGrnPend SCGrnPend = new SubContractorGrnPend();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCGrnPend.TopLevel = false;
            SCGrnPend.Parent = this.splitContainer1.Panel2;
            SCGrnPend.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCGrnPend);
            SCGrnPend.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCGrnPend.Width)) / 2), 0);
            SCGrnPend.WindowState = FormWindowState.Normal;
            SCGrnPend.StartPosition = FormStartPosition.CenterParent;
            SCGrnPend.Show();
            SCGrnPend.BringToFront();
        }

        private void rbtnItemRecon_Click(object sender, EventArgs e)
        {
            FrmItemStkReConcilation ItemStkRecon = new FrmItemStkReConcilation();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ItemStkRecon.TopLevel = false;
            ItemStkRecon.Parent = this.splitContainer1.Panel2;
            ItemStkRecon.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemStkRecon);
            ItemStkRecon.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemStkRecon.Width)) / 2), 0);
            ItemStkRecon.WindowState = FormWindowState.Normal;
            ItemStkRecon.StartPosition = FormStartPosition.CenterParent;
            ItemStkRecon.Show();
            ItemStkRecon.BringToFront();
        }

        private void rbnIssueLedger_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmItemIssueStkDet ItemIssueStkDet = new FrmItemIssueStkDet();
            splitContainer1.Panel2.Controls.Clear();
            ItemIssueStkDet.TopLevel = false;
            ItemIssueStkDet.Parent = this.splitContainer1.Panel2;
            ItemIssueStkDet.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemIssueStkDet);
            ItemIssueStkDet.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemIssueStkDet.Width)) / 2), 0);
            ItemIssueStkDet.WindowState = FormWindowState.Normal;
            ItemIssueStkDet.StartPosition = FormStartPosition.CenterParent;
            ItemIssueStkDet.Show();
            ItemIssueStkDet.BringToFront();
        }

        private void RbBtnTariff_Click(object sender, EventArgs e)
        {
           

        }

        private void RbtnGeneralIssReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnBtnSCDcReport_Click(object sender, EventArgs e)
        {
            
        }

        private void RbnBtnScGrnReports_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnbtnSupGrnReports_Click(object sender, EventArgs e)
        {
          
        }

        private void RbnBtnRetGrnReports_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnRetDcReports_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnReturnableGRN_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnReturnableDC_Click(object sender, EventArgs e)
        {
            //frmRetDc RetDC = new frmRetDc();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //RetDC.TopLevel = false;
            //RetDC.Parent = this.splitContainer1.Panel2;
            //RetDC.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(RetDC);
            //RetDC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RetDC.Width)) / 2), 0);
            //RetDC.WindowState = FormWindowState.Normal;
            //RetDC.StartPosition = FormStartPosition.CenterParent;
            //RetDC.Show();
            //RetDC.BringToFront();

        }

        private void RBtnStnInDetails_Click(object sender, EventArgs e)
        {
            FrmStockTransferInReport StkTransRpt = new FrmStockTransferInReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StkTransRpt.TopLevel = false;
            StkTransRpt.Parent = this.splitContainer1.Panel2;
            StkTransRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StkTransRpt);
            StkTransRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StkTransRpt.Width)) / 2), 0);
            StkTransRpt.WindowState = FormWindowState.Normal;
            StkTransRpt.StartPosition = FormStartPosition.CenterParent;
            StkTransRpt.Show();
            StkTransRpt.BringToFront();
        }

        private void RbtnIssueSlip_Click(object sender, EventArgs e)
        {

        }

        private void RbtnCustomerGRN_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnStockInwardNote_Click(object sender, EventArgs e)
        {
            FrmSTInwardNote FrmSTInwardNote = new FrmSTInwardNote();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FrmSTInwardNote.TopLevel = false;
            FrmSTInwardNote.Parent = this.splitContainer1.Panel2;
            FrmSTInwardNote.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmSTInwardNote);
            FrmSTInwardNote.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmSTInwardNote.Width)) / 2), 0);
            FrmSTInwardNote.WindowState = FormWindowState.Normal;
            FrmSTInwardNote.StartPosition = FormStartPosition.CenterParent;
            FrmSTInwardNote.Show();
            FrmSTInwardNote.BringToFront();
        }

        private void RbnStockOutwardNote_Click(object sender, EventArgs e)
        {
            FrmStockOutward FrmStockOutward = new FrmStockOutward();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FrmStockOutward.TopLevel = false;
            FrmStockOutward.Parent = this.splitContainer1.Panel2;
            FrmStockOutward.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmStockOutward);
            FrmStockOutward.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmStockOutward.Width)) / 2), 0);
            FrmStockOutward.WindowState = FormWindowState.Normal;
            FrmStockOutward.StartPosition = FormStartPosition.CenterParent;
            FrmStockOutward.Show();
            FrmStockOutward.BringToFront();
        }

        private void RbnFgStockLedger_Click(object sender, EventArgs e)
        {
            FrmFgStockLedger FrmFgStockLedger = new FrmFgStockLedger();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FrmFgStockLedger.TopLevel = false;
            FrmFgStockLedger.Parent = this.splitContainer1.Panel2;
            FrmFgStockLedger.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmFgStockLedger);
            FrmFgStockLedger.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmFgStockLedger.Width)) / 2), 0);
            FrmFgStockLedger.WindowState = FormWindowState.Normal;
            FrmFgStockLedger.StartPosition = FormStartPosition.CenterParent;
            FrmFgStockLedger.Show();
            FrmFgStockLedger.BringToFront();
        }

        private void RbtnSTOutward_Click(object sender, EventArgs e)
        {
          
        }

        private void RbnGateOutWard_Click(object sender, EventArgs e)
        {
            FrmGateOutward GateOutward = new FrmGateOutward();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GateOutward.TopLevel = false;
            GateOutward.Parent = this.splitContainer1.Panel2;
            GateOutward.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GateOutward);
            GateOutward.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GateOutward.Width)) / 2), 0);
            GateOutward.WindowState = FormWindowState.Normal;
            GateOutward.StartPosition = FormStartPosition.CenterParent;
            GateOutward.Show();
            GateOutward.BringToFront();
        }

        private void RBtnSCDCPendingReport_Click(object sender, EventArgs e)
        {
            FrmSCDCPendingReport SCDCPnd = new FrmSCDCPendingReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCDCPnd.TopLevel = false;
            SCDCPnd.Parent = this.splitContainer1.Panel2;
            SCDCPnd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCDCPnd);
            SCDCPnd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCDCPnd.Width)) / 2), 0);
            SCDCPnd.WindowState = FormWindowState.Normal;
            SCDCPnd.StartPosition = FormStartPosition.CenterParent;
            SCDCPnd.Show();
            SCDCPnd.BringToFront();
        }

        private void RbnCustLedger_Click(object sender, EventArgs e)
        {
            
            CustomerLedger CustLedger = new CustomerLedger();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CustLedger.TopLevel = false;
            CustLedger.Parent = this.splitContainer1.Panel2;
            CustLedger.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustLedger);
            CustLedger.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustLedger.Width)) / 2), 0);
            CustLedger.WindowState = FormWindowState.Normal;
            CustLedger.StartPosition = FormStartPosition.CenterParent;
            CustLedger.Show();
            CustLedger.BringToFront();
        }

        private void RbnScrapLedger_Click(object sender, EventArgs e)
        {

            ScrapLedger ScrapLed = new ScrapLedger();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ScrapLed.TopLevel = false;
            ScrapLed.Parent = this.splitContainer1.Panel2;
            ScrapLed.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScrapLed);
            ScrapLed.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScrapLed.Width)) / 2), 0);
            ScrapLed.WindowState = FormWindowState.Normal;
            ScrapLed.Show();
            ScrapLed.BringToFront();
        }

        private void RbtnFinalRecon_Click(object sender, EventArgs e)
        {
            FrmFinalStockRecon FinalStkRecon = new FrmFinalStockRecon();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FinalStkRecon.TopLevel = false;
            FinalStkRecon.Parent = this.splitContainer1.Panel2;
            FinalStkRecon.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FinalStkRecon);
            FinalStkRecon.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalStkRecon.Width)) / 2), 0);
            FinalStkRecon.WindowState = FormWindowState.Normal;
            FinalStkRecon.StartPosition = FormStartPosition.CenterParent;
            FinalStkRecon.Show();
            FinalStkRecon.BringToFront();
        }

        private void RbtnPartRecon_Click(object sender, EventArgs e)
        {
            FrmPartStkReConcilation PartRecon = new FrmPartStkReConcilation();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PartRecon.TopLevel = false;
            PartRecon.Parent = this.splitContainer1.Panel2;
            PartRecon.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PartRecon);
            PartRecon.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PartRecon.Width)) / 2), 0);
            PartRecon.WindowState = FormWindowState.Normal;
            PartRecon.StartPosition = FormStartPosition.CenterParent;
            PartRecon.Show();
            PartRecon.BringToFront();
        }

        private void RbtnScRecon_Click(object sender, EventArgs e)
        {
            frmScRecon ScRecon = new frmScRecon();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ScRecon.TopLevel = false;
            ScRecon.Parent = this.splitContainer1.Panel2;
            ScRecon.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScRecon);
            ScRecon.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScRecon.Width)) / 2), 0);
            ScRecon.WindowState = FormWindowState.Normal;
            ScRecon.StartPosition = FormStartPosition.CenterParent;
            ScRecon.Show();
            ScRecon.BringToFront();
        }

        private void RbtnSCOpenStk_Click(object sender, EventArgs e)
        {
            FrmSCOpenStock SCOpenStock = new FrmSCOpenStock();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCOpenStock.TopLevel = false;
            SCOpenStock.Parent = this.splitContainer1.Panel2;
            SCOpenStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCOpenStock);
            SCOpenStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCOpenStock.Width)) / 2), 0);
            SCOpenStock.WindowState = FormWindowState.Normal;
            SCOpenStock.StartPosition = FormStartPosition.CenterParent;
            SCOpenStock.Show();
            SCOpenStock.BringToFront();
        }

        private void RbtnIssueRecon_Click(object sender, EventArgs e)
        {
            FrmIssueStkRecon IssueRecon = new FrmIssueStkRecon();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            IssueRecon.TopLevel = false;
            IssueRecon.Parent = this.splitContainer1.Panel2;
            IssueRecon.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IssueRecon);
            IssueRecon.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IssueRecon.Width)) / 2), 0);
            IssueRecon.WindowState = FormWindowState.Normal;
            IssueRecon.StartPosition = FormStartPosition.CenterParent;
            IssueRecon.Show();
            IssueRecon.BringToFront();
        }

        private void RbtnStockStatement_Click(object sender, EventArgs e)
        {
            FrmStockStatement StockStatement = new FrmStockStatement();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockStatement.TopLevel = false;
            StockStatement.Parent = this.splitContainer1.Panel2;
            StockStatement.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockStatement);
            StockStatement.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockStatement.Width)) / 2), 0);
            StockStatement.WindowState = FormWindowState.Normal;
            StockStatement.StartPosition = FormStartPosition.CenterParent;
            StockStatement.Show();
            StockStatement.BringToFront();
        }

        private void RBtnStockSummary_Click(object sender, EventArgs e)
        {

            FrmStockSummary StockSummary = new FrmStockSummary();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockSummary.TopLevel = false;
            StockSummary.Parent = this.splitContainer1.Panel2;
            StockSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockSummary);
            StockSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockSummary.Width)) / 2), 0);
            StockSummary.WindowState = FormWindowState.Normal;
            StockSummary.Show();
            StockSummary.BringToFront();
        }

        private void RbtnSubcontractorDCVsGRN_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnStockValue_Click(object sender, EventArgs e)
        {
            FrmStockValuation StockSummary = new FrmStockValuation();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockSummary.TopLevel = false;
            StockSummary.Parent = this.splitContainer1.Panel2;
            StockSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockSummary);
            StockSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockSummary.Width)) / 2), 0);
            StockSummary.WindowState = FormWindowState.Normal;
            StockSummary.Show();
            StockSummary.BringToFront();
        }

        private void RbtnProductionRequest_Click(object sender, EventArgs e)
        {
            FrmProductionRequest PrdRequest = new FrmProductionRequest();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PrdRequest.TopLevel = false;
            PrdRequest.Parent = this.splitContainer1.Panel2;
            PrdRequest.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PrdRequest);
            PrdRequest.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PrdRequest.Width)) / 2), 0);
            PrdRequest.WindowState = FormWindowState.Normal;
            PrdRequest.Show();
            PrdRequest.BringToFront();

        }

        private void RbtnProductionGrn_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnProdReqRpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RBtnProdGRNRpt_Click(object sender, EventArgs e)
        {
           
        }

        private void RbnRmRate_Click(object sender, EventArgs e)
        {
            FrmRmRateReport PrdGrn = new FrmRmRateReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PrdGrn.TopLevel = false;
            PrdGrn.Parent = this.splitContainer1.Panel2;
            PrdGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PrdGrn);
            PrdGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PrdGrn.Width)) / 2), 0);
            PrdGrn.WindowState = FormWindowState.Normal;
            PrdGrn.Show();
            PrdGrn.BringToFront();
        }

        private void RbnStores_RibbonEvent(object sender, C1.Win.C1Ribbon.RibbonEventArgs e)
        {

        }

        private void RbtnGateOutwardRpt_Click(object sender, EventArgs e)
        {
            GateOutwardRpt GateOutward = new GateOutwardRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GateOutward.TopLevel = false;
            GateOutward.Parent = this.splitContainer1.Panel2;
            GateOutward.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GateOutward);
            GateOutward.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GateOutward.Width)) / 2), 0);
            GateOutward.WindowState = FormWindowState.Normal;
            GateOutward.Show();
            GateOutward.BringToFront();
        }

        private void RBtnGateInwardSummary_Click(object sender, EventArgs e)
        {
            FrmGateInwardSummaryRpt Gateinwardsummaryrpt = new FrmGateInwardSummaryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Gateinwardsummaryrpt.TopLevel = false;
            Gateinwardsummaryrpt.Parent = this.splitContainer1.Panel2;
            Gateinwardsummaryrpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Gateinwardsummaryrpt);
            Gateinwardsummaryrpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Gateinwardsummaryrpt.Width)) / 2), 0);
            Gateinwardsummaryrpt.WindowState = FormWindowState.Normal;
            Gateinwardsummaryrpt.StartPosition = FormStartPosition.CenterParent;
            Gateinwardsummaryrpt.Show();
            Gateinwardsummaryrpt.BringToFront();
        }

        private void RbnBOMPRICE_Click(object sender, EventArgs e)
        {
            FrmBomCost BomCost = new FrmBomCost();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BomCost.TopLevel = false;
            BomCost.Parent = this.splitContainer1.Panel2;
            BomCost.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BomCost);
            BomCost.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BomCost.Width)) / 2), 0);
            BomCost.WindowState = FormWindowState.Normal;
            BomCost.StartPosition = FormStartPosition.CenterParent;
            BomCost.Show();
            BomCost.BringToFront();
        }

        private void RbnStockValueWeight_Click(object sender, EventArgs e)
        {
            FrmStockValuationWeight StockValuationWeight = new FrmStockValuationWeight();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockValuationWeight.TopLevel = false;
            StockValuationWeight.Parent = this.splitContainer1.Panel2;
            StockValuationWeight.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockValuationWeight);
            StockValuationWeight.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockValuationWeight.Width)) / 2), 0);
            StockValuationWeight.WindowState = FormWindowState.Normal;
            StockValuationWeight.StartPosition = FormStartPosition.CenterParent;
            StockValuationWeight.Show();
            StockValuationWeight.BringToFront();
        }

        private void RbtnGateInwardReport_Click(object sender, EventArgs e)
        {
          

        }

        private void RbtnStnReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnCustGrnSummary_Click(object sender, EventArgs e)
        {
            GRNSummaryReport GRNSummaryReport = new GRNSummaryReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GRNSummaryReport.TopLevel = false;
            GRNSummaryReport.Parent = this.splitContainer1.Panel2;
            GRNSummaryReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GRNSummaryReport);
            GRNSummaryReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GRNSummaryReport.Width)) / 2), 0);
            GRNSummaryReport.WindowState = FormWindowState.Normal;
            GRNSummaryReport.Show();
            GRNSummaryReport.BringToFront();
        }

        private void RbtnCustRecon_Click(object sender, EventArgs e)
        {

            FrmCustStkRecon CustStkRecon = new FrmCustStkRecon();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CustStkRecon.TopLevel = false;
            CustStkRecon.Parent = this.splitContainer1.Panel2;
            CustStkRecon.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustStkRecon);
            CustStkRecon.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustStkRecon.Width)) / 2), 0);
            CustStkRecon.WindowState = FormWindowState.Normal;
            CustStkRecon.Show();
            CustStkRecon.BringToFront();
        }

        private void RbtnCustOpen_Click(object sender, EventArgs e)
        {
            FrmCustStkOpening CustOpening = new FrmCustStkOpening();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CustOpening.TopLevel = false;
            CustOpening.Parent = this.splitContainer1.Panel2;
            CustOpening.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustOpening);
            CustOpening.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustOpening.Width)) / 2), 0);
            CustOpening.WindowState = FormWindowState.Normal;
            CustOpening.Show();
            CustOpening.BringToFront();
        }

        private void RbtnStockTransferWC_Click(object sender, EventArgs e)
        {
            FrmStockTransfer StockTranferWC = new FrmStockTransfer();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            StockTranferWC.TopLevel = false;
            StockTranferWC.Parent = this.splitContainer1.Panel2;
            StockTranferWC.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(StockTranferWC);
            StockTranferWC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(StockTranferWC.Width)) / 2), 0);
            StockTranferWC.WindowState = FormWindowState.Normal;
            StockTranferWC.Show();
            StockTranferWC.BringToFront();
        }

        private void RbtnInOutHist_Click(object sender, EventArgs e)
        {

            
        }

        private void RbnSubContractorDCVsGrn_Click(object sender, EventArgs e)
        {
            FrmSCDCVsGRNReport SCDCVsGRNReport = new FrmSCDCVsGRNReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCDCVsGRNReport.TopLevel = false;
            SCDCVsGRNReport.Parent = this.splitContainer1.Panel2;
            SCDCVsGRNReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCDCVsGRNReport);
            SCDCVsGRNReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCDCVsGRNReport.Width)) / 2), 0);
            SCDCVsGRNReport.WindowState = FormWindowState.Normal;
            SCDCVsGRNReport.Show();
            SCDCVsGRNReport.BringToFront();
        }

        private void RbnInOutDeleteHist_Click(object sender, EventArgs e)
        {
            FrmInwardOutwardHistory InOutHist = new FrmInwardOutwardHistory();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InOutHist.TopLevel = false;
            InOutHist.Parent = this.splitContainer1.Panel2;
            InOutHist.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InOutHist);
            InOutHist.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InOutHist.Width)) / 2), 0);
            InOutHist.WindowState = FormWindowState.Normal;
            InOutHist.Show();
            InOutHist.BringToFront();
        }

        private void RbtnInspectionPPM_Click(object sender, EventArgs e)
        {
         
        }

        private void RbnReturnableDcSumm_Click(object sender, EventArgs e)
        {
            FrmReturableDCSummaryReport RetDcSum = new FrmReturableDCSummaryReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RetDcSum.TopLevel = false;
            RetDcSum.Parent = this.splitContainer1.Panel2;
            RetDcSum.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RetDcSum);
            RetDcSum.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RetDcSum.Width)) / 2), 0);
            RetDcSum.WindowState = FormWindowState.Normal;
            RetDcSum.Show();
            RetDcSum.BringToFront();
        }

        private void RbnRetDcGrnReport_Click(object sender, EventArgs e)
        {
            FrmRetDcGrnReport RetDcVsGrn = new FrmRetDcGrnReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RetDcVsGrn.TopLevel = false;
            RetDcVsGrn.Parent = this.splitContainer1.Panel2;
            RetDcVsGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RetDcVsGrn);
            RetDcVsGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RetDcVsGrn.Width)) / 2), 0);
            RetDcVsGrn.WindowState = FormWindowState.Normal;
            RetDcVsGrn.Show();
            RetDcVsGrn.BringToFront();
        }

        private void RbtnOutwardPendRpt_Click(object sender, EventArgs e)
        {

            FrmGateOutwardPendRpt GateOutPend = new FrmGateOutwardPendRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            GateOutPend.TopLevel = false;
            GateOutPend.Parent = this.splitContainer1.Panel2;
            GateOutPend.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GateOutPend);
            GateOutPend.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GateOutPend.Width)) / 2), 0);
            GateOutPend.WindowState = FormWindowState.Normal;
            GateOutPend.Show();
            GateOutPend.BringToFront();
        }

        private void RbnReworkMatIssue_Click(object sender, EventArgs e)
        {
            FrmReworkMatIssue ReworkMatIssue = new FrmReworkMatIssue();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReworkMatIssue.TopLevel = false;
            ReworkMatIssue.Parent = this.splitContainer1.Panel2;
            ReworkMatIssue.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ReworkMatIssue);
            ReworkMatIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ReworkMatIssue.Width)) / 2), 0);
            ReworkMatIssue.WindowState = FormWindowState.Normal;
            ReworkMatIssue.Show();
            ReworkMatIssue.BringToFront();
        }

        private void RbtnWCWiseStockvalue_Click(object sender, EventArgs e)
        {

        }

        private void splitContainer1_Panel2_Paint(object sender, PaintEventArgs e)
        {



        }

        private void RbtnInOutdetails_Click(object sender, EventArgs e)
        {
            FrmInOutStockMovement InOutStockMovement = new FrmInOutStockMovement();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InOutStockMovement.TopLevel = false;
            InOutStockMovement.Parent = this.splitContainer1.Panel2;
            InOutStockMovement.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InOutStockMovement);
            InOutStockMovement.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InOutStockMovement.Width)) / 2), 0);
            InOutStockMovement.WindowState = FormWindowState.Normal;
            InOutStockMovement.Show();
            InOutStockMovement.BringToFront();
        }

        private void RbtnInoutdetailsRpt_Click(object sender, EventArgs e)
        {
            //InOutStockMovementRpt InOutStockMovementRpt = new InOutStockMovementRpt();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //InOutStockMovementRpt.TopLevel = false;
            //InOutStockMovementRpt.Parent = this.splitContainer1.Panel2;
            //InOutStockMovementRpt.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(InOutStockMovementRpt);
            //InOutStockMovementRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InOutStockMovementRpt.Width)) / 2), 0);
            //InOutStockMovementRpt.WindowState = FormWindowState.Normal;
            //InOutStockMovementRpt.Show();
            //InOutStockMovementRpt.BringToFront();
        }

        private void RbtnBarcodePrint_Click(object sender, EventArgs e)
        {
            PrintBarCode PrintBarcode = new PrintBarCode();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PrintBarcode.TopLevel = false;
            PrintBarcode.Parent = this.splitContainer1.Panel2;
            PrintBarcode.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PrintBarcode);
            PrintBarcode.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PrintBarcode.Width)) / 2), 0);
            PrintBarcode.WindowState = FormWindowState.Normal;
            PrintBarcode.Show();
            PrintBarcode.BringToFront();
        }

        private void RbnBtSCustGrnReports_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnSTNOUT_Click(object sender, EventArgs e)
        {

        }

        private void RbtnStockOutwardReport_Click(object sender, EventArgs e)
        {
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //RepNewAssign("StockTransferInwardNote", "Tbl_STInwardHd", "Reports//StockInwardRpt.rpt", "LocationCode", "Location Code", "Reports//StockInwardRpt.rpt", "STInwardDate", "StockInward Date", 0, "STInwardDate", 0, 1, 0, "RetItemCode", "Item Code", "", "", 0, "Stock Transfer Inward Note", 1, "AccYear");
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

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
        //    FrmJobCardWiseStockRpt JobCardWiseStock = new FrmJobCardWiseStockRpt();
        //    ControlsMin();
        //    splitContainer1.Panel2.Controls.Clear();
        //    JobCardWiseStock.TopLevel = false;
        //    JobCardWiseStock.Parent = this.splitContainer1.Panel2;
        //    JobCardWiseStock.Dock = DockStyle.None;
        //    splitContainer1.Panel2.Controls.Add(JobCardWiseStock);
        //    JobCardWiseStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobCardWiseStock.Width)) / 2), 0);
        //    JobCardWiseStock.WindowState = FormWindowState.Normal;
        //    JobCardWiseStock.Show();
        //    JobCardWiseStock.BringToFront();
        }

        private void ribbonButton2_Click(object sender, EventArgs e)
        {
            //FrmSTInOutReport STInOut = new FrmSTInOutReport();
            //ControlsMin();
            //splitContainer1.Panel2.Controls.Clear();
            //STInOut.TopLevel = false;
            //STInOut.Parent = this.splitContainer1.Panel2;
            //STInOut.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(STInOut);
            //STInOut.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(STInOut.Width)) / 2), 0);
            //STInOut.WindowState = FormWindowState.Normal;
            //STInOut.Show();
            //STInOut.BringToFront();
        }

        private void ribBtnScrapRec_Click(object sender, EventArgs e)
        {
            FrmScrapStkReConcilation ScrapRecon = new FrmScrapStkReConcilation();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ScrapRecon.TopLevel = false;
            ScrapRecon.Parent = this.splitContainer1.Panel2;
            ScrapRecon.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ScrapRecon);
            ScrapRecon.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ScrapRecon.Width)) / 2), 0);
            ScrapRecon.WindowState = FormWindowState.Normal;
            ScrapRecon.Show();
            ScrapRecon.BringToFront();
        }

        private void RbtnGrnWiseStockRbt_Click(object sender, EventArgs e)
        {
            //FrmGrnWiseStockNew STInspection = new FrmGrnWiseStockNew();
            //splitContainer1.Panel2.Controls.Clear();
            //STInspection.TopLevel = false;
            //STInspection.Parent = this.splitContainer1.Panel2;
            //STInspection.Dock = DockStyle.None;
            //splitContainer1.Panel2.Controls.Add(STInspection);
            //STInspection.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(STInspection.Width)) / 2), 0);
            //STInspection.WindowState = FormWindowState.Normal;
            //STInspection.StartPosition = FormStartPosition.CenterParent;
            //STInspection.Show();
            //STInspection.BringToFront();
        }

        private void RbtnCustomerGRN_Click_1(object sender, EventArgs e)
        {

            FrmCustGrn CustomerGrn = new FrmCustGrn();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            CustomerGrn.TopLevel = false;
            CustomerGrn.Parent = this.splitContainer1.Panel2;
            CustomerGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CustomerGrn);
            CustomerGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CustomerGrn.Width)) / 2), 0);
            CustomerGrn.WindowState = FormWindowState.Normal;
            CustomerGrn.StartPosition = FormStartPosition.CenterParent;
            CustomerGrn.Show();
            CustomerGrn.BringToFront();

        }

        private void RbtnSupplierGRN_Click_1(object sender, EventArgs e)
        {
            FrmSupGrn SupplierGrn = new FrmSupGrn();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SupplierGrn.TopLevel = false;
            SupplierGrn.Parent = this.splitContainer1.Panel2;
            SupplierGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SupplierGrn);
            SupplierGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SupplierGrn.Width)) / 2), 0);
            SupplierGrn.WindowState = FormWindowState.Normal;
            SupplierGrn.StartPosition = FormStartPosition.CenterParent;
            SupplierGrn.Show();
            SupplierGrn.BringToFront();
        }

        private void RbtnSubcontractorGRN_Click_1(object sender, EventArgs e)
        {
            FrmSCGrn SCGrn = new FrmSCGrn();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCGrn.TopLevel = false;
            SCGrn.Parent = this.splitContainer1.Panel2;
            SCGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCGrn);
            SCGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCGrn.Width)) / 2), 0);
            SCGrn.WindowState = FormWindowState.Normal;
            SCGrn.StartPosition = FormStartPosition.CenterParent;
            SCGrn.Show();
            SCGrn.BringToFront();
        }

        private void RbtnReturnableGRN_Click_1(object sender, EventArgs e)
        {
            frmRetGrn RetGRN = new frmRetGrn();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RetGRN.TopLevel = false;
            RetGRN.Parent = this.splitContainer1.Panel2;
            RetGRN.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RetGRN);
            RetGRN.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RetGRN.Width)) / 2), 0);
            RetGRN.WindowState = FormWindowState.Normal;
            RetGRN.StartPosition = FormStartPosition.CenterParent;
            RetGRN.Show();
            RetGRN.BringToFront();
        }

        private void RbtnProductionGrn_Click_1(object sender, EventArgs e)
        {
            FrmProductionGrn PrdGrn = new FrmProductionGrn();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            PrdGrn.TopLevel = false;
            PrdGrn.Parent = this.splitContainer1.Panel2;
            PrdGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PrdGrn);
            PrdGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PrdGrn.Width)) / 2), 0);
            PrdGrn.WindowState = FormWindowState.Normal;
            PrdGrn.Show();
            PrdGrn.BringToFront();
        }

        private void RbtGenIssue_Click(object sender, EventArgs e)
        {

        }

        private void RbtnMaterialIssue_Click_1(object sender, EventArgs e)
        {
            FrmMatIssue MatIssue = new FrmMatIssue();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MatIssue.TopLevel = false;
            MatIssue.Parent = this.splitContainer1.Panel2;
            MatIssue.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatIssue);
            MatIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatIssue.Width)) / 2), 0);
            MatIssue.WindowState = FormWindowState.Normal;
            MatIssue.StartPosition = FormStartPosition.CenterParent;
            MatIssue.Show();
            MatIssue.BringToFront();
        }

        private void RbtnGeneralIssue_Click_1(object sender, EventArgs e)
        {
            FrmGenMatIss GeneralMatIss = new FrmGenMatIss();
            splitContainer1.Panel2.Controls.Clear();
            GeneralMatIss.TopLevel = false;
            GeneralMatIss.Parent = this.splitContainer1.Panel2;
            GeneralMatIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GeneralMatIss);
            GeneralMatIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GeneralMatIss.Width)) / 2), 0);
            GeneralMatIss.WindowState = FormWindowState.Normal;
            GeneralMatIss.StartPosition = FormStartPosition.CenterParent;
            GeneralMatIss.Show();
            GeneralMatIss.BringToFront();
        }

        private void RbtnReturnableDC_Click_1(object sender, EventArgs e)
        {
            frmRetDc RetDC = new frmRetDc();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RetDC.TopLevel = false;
            RetDC.Parent = this.splitContainer1.Panel2;
            RetDC.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RetDC);
            RetDC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RetDC.Width)) / 2), 0);
            RetDC.WindowState = FormWindowState.Normal;
            RetDC.StartPosition = FormStartPosition.CenterParent;
            RetDC.Show();
            RetDC.BringToFront();
        }

        private void RbtnSubcontractorDC_Click_1(object sender, EventArgs e)
        {
            FrmSubDc SCDC = new FrmSubDc();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SCDC.TopLevel = false;
            SCDC.Parent = this.splitContainer1.Panel2;
            SCDC.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SCDC);
            SCDC.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SCDC.Width)) / 2), 0);
            SCDC.WindowState = FormWindowState.Normal;
            SCDC.StartPosition = FormStartPosition.CenterParent;
            SCDC.Show();
            SCDC.BringToFront();
        }

        private void RbtStockDetailsReport_Click(object sender, EventArgs e)
        {
            FrmStockDetails RejStock = new FrmStockDetails();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RejStock.TopLevel = false;
            RejStock.Parent = this.splitContainer1.Panel2;
            RejStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RejStock);
            RejStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RejStock.Width)) / 2), 0);
            RejStock.WindowState = FormWindowState.Normal;
            RejStock.StartPosition = FormStartPosition.CenterParent;
            RejStock.Show();
            RejStock.BringToFront();
        }

        private void RbnBtOverallStockValue_Click(object sender, EventArgs e)
        {
            FrmItemStockTracking ItemStock = new FrmItemStockTracking();
            splitContainer1.Panel2.Controls.Clear();
            ItemStock.TopLevel = false;
            ItemStock.Parent = this.splitContainer1.Panel2;
            ItemStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemStock);
            ItemStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemStock.Width)) / 2), 0);
            ItemStock.WindowState = FormWindowState.Normal;
            ItemStock.StartPosition = FormStartPosition.CenterParent;
            ItemStock.Show();
            ItemStock.BringToFront();
        }

        private void RbtInoutdetailsRpt_Click(object sender, EventArgs e)
        {
            InOutStockMovementRpt InOutStockMovementRpt = new InOutStockMovementRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InOutStockMovementRpt.TopLevel = false;
            InOutStockMovementRpt.Parent = this.splitContainer1.Panel2;
            InOutStockMovementRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InOutStockMovementRpt);
            InOutStockMovementRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InOutStockMovementRpt.Width)) / 2), 0);
            InOutStockMovementRpt.WindowState = FormWindowState.Normal;
            InOutStockMovementRpt.Show();
            InOutStockMovementRpt.BringToFront();
        }

        private void RbtnJobCardWise_Click(object sender, EventArgs e)
        {

            FrmJobCardWiseStockRpt JobCardWiseStock = new FrmJobCardWiseStockRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            JobCardWiseStock.TopLevel = false;
            JobCardWiseStock.Parent = this.splitContainer1.Panel2;
            JobCardWiseStock.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobCardWiseStock);
            JobCardWiseStock.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobCardWiseStock.Width)) / 2), 0);
            JobCardWiseStock.WindowState = FormWindowState.Normal;
            JobCardWiseStock.Show();
            JobCardWiseStock.BringToFront();
        }

        private void RbtnSTInOut_Click(object sender, EventArgs e)
        {
            FrmSTInOutReport STInOut = new FrmSTInOutReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            STInOut.TopLevel = false;
            STInOut.Parent = this.splitContainer1.Panel2;
            STInOut.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(STInOut);
            STInOut.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(STInOut.Width)) / 2), 0);
            STInOut.WindowState = FormWindowState.Normal;
            STInOut.Show();
            STInOut.BringToFront();
        }

        private void RbtGrnWiseStockRbt_Click(object sender, EventArgs e)
        {
            FrmGrnWiseStockNew STInspection = new FrmGrnWiseStockNew();
            splitContainer1.Panel2.Controls.Clear();
            STInspection.TopLevel = false;
            STInspection.Parent = this.splitContainer1.Panel2;
            STInspection.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(STInspection);
            STInspection.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(STInspection.Width)) / 2), 0);
            STInspection.WindowState = FormWindowState.Normal;
            STInspection.StartPosition = FormStartPosition.CenterParent;
            STInspection.Show();
            STInspection.BringToFront();
        }

        private void RbtStockInwardReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtSubcontractorStockReport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbBtnIssueStock_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtStockOutwardReport_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RepNewAssign("StockTransferInwardNote", "Tbl_STInwardHd", "Reports//StockInwardRpt.rpt", "LocationCode", "Location Code", "Reports//StockInwardRpt.rpt", "STInwardDate", "StockInward Date", 0, "STInwardDate", 0, 1, 0, "RetItemCode", "Item Code", "", "", 0, "Stock Transfer Inward Note", 1, "AccYear");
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

        private void RbtnBtnFormJJ_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            //ReportAssign("SCDC", "Tbl_ScDcHd", "Reports//FormJJ.rpt", "LocationCode", "Location Code", "Reports//FormJJ.rpt", "", "", 0, "DesMemoDate", 0, 1, 0, "DesMemoNo", "Dc No", "", "", 0, "Form JJ", 1);
            ReportAssign("JJ", "Tbl_ScDcHd", "Reports//FormJJ.rpt", "LocationCode", "Location Code", "Reports//FormJJ.rpt", "", "", 0, "DesMemoDate", 0, 1, 0, "DesMemoNo", "Dc No", "", "", 0, "Form JJ", 1);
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

        private void RbtnMDA_Click(object sender, EventArgs e)
        {
            FrmMaterialDiscrepancyAdvice MaterialDiscrepancyAdvice = new FrmMaterialDiscrepancyAdvice();
            splitContainer1.Panel2.Controls.Clear();
            MaterialDiscrepancyAdvice.TopLevel = false;
            MaterialDiscrepancyAdvice.Parent = this.splitContainer1.Panel2;
            MaterialDiscrepancyAdvice.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MaterialDiscrepancyAdvice);
            MaterialDiscrepancyAdvice.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MaterialDiscrepancyAdvice.Width)) / 2), 0);
            MaterialDiscrepancyAdvice.WindowState = FormWindowState.Normal;
            MaterialDiscrepancyAdvice.StartPosition = FormStartPosition.CenterParent;
            MaterialDiscrepancyAdvice.Show();
            MaterialDiscrepancyAdvice.BringToFront();

        }

        private void RbtnFrmGenMatIssue_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnGenlMatReq_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnFrmGenMatVsIssue_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnPendingCustDcNo_Click(object sender, EventArgs e)
        {
            FrmPendingCustomerDcNo PendingcustDCNo= new FrmPendingCustomerDcNo();
            splitContainer1.Panel2.Controls.Clear();
            PendingcustDCNo.TopLevel = false;
            PendingcustDCNo.Parent = this.splitContainer1.Panel2;
            PendingcustDCNo.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(PendingcustDCNo);
            PendingcustDCNo.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(PendingcustDCNo.Width)) / 2), 0);
            PendingcustDCNo.WindowState = FormWindowState.Normal;
            PendingcustDCNo.StartPosition = FormStartPosition.CenterParent;
            PendingcustDCNo.Show();
            PendingcustDCNo.BringToFront();
        }

        private void RbtnOpeningstockrpt_Click(object sender, EventArgs e)
        {
            FrmItemWiseOpeningReport ItemWiseOpeningReport = new FrmItemWiseOpeningReport();
            splitContainer1.Panel2.Controls.Clear();
            ItemWiseOpeningReport.TopLevel = false;
            ItemWiseOpeningReport.Parent = this.splitContainer1.Panel2;
            ItemWiseOpeningReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemWiseOpeningReport);
            ItemWiseOpeningReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemWiseOpeningReport.Width)) / 2), 0);
            ItemWiseOpeningReport.WindowState = FormWindowState.Normal;
            ItemWiseOpeningReport.StartPosition = FormStartPosition.CenterParent;
            ItemWiseOpeningReport.Show();
            ItemWiseOpeningReport.BringToFront();
        }

        private void Rbtnopeningstokcreport_Click(object sender, EventArgs e)
        {
            FrmItemWiseOpeningReport ItemWiseOpeningReport = new FrmItemWiseOpeningReport();
            splitContainer1.Panel2.Controls.Clear();
            ItemWiseOpeningReport.TopLevel = false;
            ItemWiseOpeningReport.Parent = this.splitContainer1.Panel2;
            ItemWiseOpeningReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemWiseOpeningReport);
            ItemWiseOpeningReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemWiseOpeningReport.Width)) / 2), 0);
            ItemWiseOpeningReport.WindowState = FormWindowState.Normal;
            ItemWiseOpeningReport.StartPosition = FormStartPosition.CenterParent;
            ItemWiseOpeningReport.Show();
            ItemWiseOpeningReport.BringToFront();
        }

        private void RbtnMDAreport_Click(object sender, EventArgs e)
        {
           
        }

        private void RbtnCustGRNVSDCSummary_Click(object sender, EventArgs e)
        {
            FrmCustomerGrnVsDcReport ItemWiseOpeningReport = new FrmCustomerGrnVsDcReport();
            splitContainer1.Panel2.Controls.Clear();
            ItemWiseOpeningReport.TopLevel = false;
            ItemWiseOpeningReport.Parent = this.splitContainer1.Panel2;
            ItemWiseOpeningReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemWiseOpeningReport);
            ItemWiseOpeningReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemWiseOpeningReport.Width)) / 2), 0);
            ItemWiseOpeningReport.WindowState = FormWindowState.Normal;
            ItemWiseOpeningReport.StartPosition = FormStartPosition.CenterParent;
            ItemWiseOpeningReport.Show();
            ItemWiseOpeningReport.BringToFront();
        }

        private void RbtnBankStatement_Click(object sender, EventArgs e)
        {
            FrmBankStockStatement1 BankStockStatement1 = new FrmBankStockStatement1();
            splitContainer1.Panel2.Controls.Clear();
            BankStockStatement1.TopLevel = false;
            BankStockStatement1.Parent = this.splitContainer1.Panel2;
            BankStockStatement1.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BankStockStatement1);
            BankStockStatement1.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BankStockStatement1.Width)) / 2), 0);
            BankStockStatement1.WindowState = FormWindowState.Normal;
            BankStockStatement1.StartPosition = FormStartPosition.CenterParent;
            BankStockStatement1.Show();
            BankStockStatement1.BringToFront();
        }

        private void Rbtnoperwisestockrpt_Click(object sender, EventArgs e)
        {

            FrmJobCardItemWise ProductionPlan = new FrmJobCardItemWise();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ProductionPlan.TopLevel = false;
            ProductionPlan.Parent = this.splitContainer1.Panel2;
            ProductionPlan.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ProductionPlan);
            ProductionPlan.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ProductionPlan.Width)) / 2), 0);
            ProductionPlan.WindowState = FormWindowState.Normal;
            ProductionPlan.StartPosition = FormStartPosition.CenterParent;
            ProductionPlan.Show();
            ProductionPlan.BringToFront();
        }

        private void RbtnGateInwardReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            // ReportAssign("ProdGRN", "Tbl_ProductionGrnHd", "Reports//ProductionGrn.rpt", "LocationCode", "Location Code", "Reports//ProductionGrn.rpt", "", "", 0, "ProductionGrnDate", 0, 1, 0, "ProductionGrnNo", "Production GRN No", "", "", 0, "Production GRN", 1);
            ReportAssign("GateInwardSupplier", "Tbl_GateInward", "Reports\\GateInwardSupplier.rpt", "vendorcode", "Vendor code", "Reports\\GateInwardSupplier.rpt", "", "", 0, "InwardDate", 0, 0, 0, "", "", "", "", 0, "Gate Inward Supplier", 0);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbBtnIssueStock_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("IssueStock", "Tbl_ItemIssueStock", "Reports//IssueStock.rpt", "LocationCode", "Location Code", "Reports//IssueStock.rpt", "LocationName", "Location Name", 0, "", 0, 1, 0, "ItemCode", "Item Code", "", "", 0, "Issue Stock", 0);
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

        private void RbnBtnRetGrnReports_Click_1(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("RetGRN", "Tbl_RetGrnHd", "Reports//ReturnableGRN.rpt", "LocationCode", "Location Code", "Reports//ReturnableGRN.rpt", "", "", 0, "GrnDate", 0, 1, 0, "GrnNo", "GRN No", "", "", 0, "Returnable GRN", 1);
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

        private void RbnBtnScDcReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SCDC", "Tbl_ScDcHd", "Reports//SCDC.rpt", "LocationCode", "Location Code", "Reports//SCDC.rpt", "", "", 0, "DesMemoDate", 0, 1, 0, "DesMemoNo", "Dc No", "", "", 0, "Subcontractor DC", 1);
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

        private void RbnBtnScGrnReports_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SubGrn", "Tbl_SCGrnHd", "Reports\\SubGrn.rpt", "SCGrnNo", "SubGrn No", "Reports\\SubGrn.rpt", "SCGrnDate", "SubGrn Date", 0, "SCGrnDate", 0, 0, 0, "", "", "", "", 0, "SubContractor GRN", 1);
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

        private void RbnbtnSupGrnReports_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RepNewAssign("SupplierGRN", "Tbl_SupGrnHd", "Reports\\GRNSupplierTran.rpt", "GrnNo", "GRN No", "Reports\\GRNSupplierTran.rpt", "GrnDate", "GRN Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Supplier GRN", 1, "AccYear");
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

        private void RbnInOutDeleteHist_Click_1(object sender, EventArgs e)
        {

        }

        private void RbtStockInwardReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RepNewAssign("InwardStock", "Tbl_StockInwardNoteHd", "Reports//StockInwardRpt.rpt", "LocationCode", "Location Code", "Reports//StockInwardRpt.rpt", "StockInwardDate", "StockInward Date", 0, "StockInwardDate", 0, 1, 0, "ItemCode", "Item Code", "", "", 0, "Stock Inward", 1, "AccYear");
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

        private void RbtSubcontractorStockReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SCStock", "Tbl_ScStock", "Reports//SCStockDetails.rpt", "LocationCode", "Location Code", "Reports//SCStockDetails.rpt", "ItemCode", "Item Code", 0, "", 0, 1, 0, "ScCode", "Subcontractor Code", "ItemCode", "Item Code", 0, "SubContractor Stock", 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Report.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
        }

        private void RbtnGeneralIssReport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("GenMaterialIssue", "Tbl_GenMatIssHd", "Reports\\GenIssMat.rpt", "LocationCode", "Location Code", "Reports\\GenIssMat.rpt", "", "", 0, "", 0, 1, 0, "IssueNo", "Issue No", "", "", 0, "General Material Issue", 0);
            RepNew.MdiParent = this;
            RepNew.TopLevel = false;
            RepNew.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RepNew);
            RepNew.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RepNew.Width)) / 2), 0);
            RepNew.WindowState = FormWindowState.Normal;
            RepNew.Show();
            RepNew.BringToFront();
            RepNew.FormActivated();
            RepNew.OptAll.Visible = false;
        }

        private void RbtnMDAreport_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("MDAREPORT", "Tbl_MatdisAdviceHd", "Reports\\MDA.rpt", "EntryNo", "Entry No", "Reports\\MDA.rpt", "", "", 0, "EntryDate", 0, 1, 0, "", "", "", "", 0, "Material Discrepancy Advice", 1, "Accyear");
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

        private void RbnBtSCustGrnReports_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("CustomerGrn", "Tbl_CustGrnHd", "Reports\\CustGrn.rpt", "LocationCode", "Location Code", "Reports\\CustGrn.rpt", "", "", 0, "GrnDate", 0, 1, 0, "GrnNo", "Grn No", "", "", 0, "Customer GRN", 1, "AccYear");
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

        private void RbtnIssueSlip_Click_1(object sender, EventArgs e)
        {

            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("IssueSlip", "Tbl_MatIssHd", "Reports//MaterialIssue.rpt", "LocationCode", "Location Code", "Reports//MaterialIssue.rpt", "", "", 0, "IssueDate", 0, 1, 0, "IssueNo", "Issue No", "", "", 0, "Issue Slip", 1);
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

        private void RbtnSupplierGrnSummary_Click_1(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RepNewAssign("SuppGRNSummary", "Tbl_SupGrnHd", "Reports\\SupGRNSum.rpt", "SupplierCode", "Supplier Code", "Reports\\SupGRNSum.rpt", "", "", 0, "GrnDate", 0, 0, 0, "", "", "", "", 1, "Supplier GRN Summary Crystal", 1, "AccYear");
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

        private void RbtnProdReqRpt_Click_1(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ProdReq", "Tbl_productionReqhd", "Reports//ProductionRequest.rpt", "LocationCode", "Location Code", "Reports//ProductionRequest.rpt", "", "", 0, "ProdRequestDate", 0, 1, 0, "ProdRequestNo", "Production Request No", "", "", 0, "Production Request", 1);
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

        private void RBtnProdGRNRpt_Click_1(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("ProdGRN", "Tbl_ProductionGrnHd", "Reports//ProductionGrn.rpt", "LocationCode", "Location Code", "Reports//ProductionGrn.rpt", "", "", 0, "ProductionGrnDate", 0, 1, 0, "ProductionGrnNo", "Production GRN No", "", "", 0, "Production GRN", 1);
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

        private void RbtnRetDcReports_Click_1(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            // ReportAssign("RetDC", "Tbl_RetDcHd", "Reports//RetDcTran.rpt", "LocationCode", "Location Code", "Reports//RetDcTran.rpt", "", "", 0, "DcDate", 0, 1, 0, "DcNo", "Dc No", "", "", 0, "Returnable DC", 1);
            ReportAssign("RetDC", "Tbl_RetDcHd", "Reports//ReturnableDC.rpt", "LocationCode", "Location Code", "Reports//ReturnableDC.rpt", "", "", 0, "DcDate", 0, 1, 0, "DcNo", "Dc No", "", "", 0, "Returnable DC", 1);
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

        private void RbtnStnReport_Click_1(object sender, EventArgs e)
        {
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("STOutward", "Tbl_STOutwardHd", "Reports//STOutwardTrans.rpt", "LocationCode", "Location Code", "Reports//STOutwardTrans.rpt", "", "", 0, "OutwardDate", 0, 1, 0, "OutwardNo", "Outward No", "", "", 0, "Stock Outward", 1);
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

        private void RbBtnPoVsGrnPnding_Click_1(object sender, EventArgs e)
        {
            FrmPoVsGRNPendDetails POvsGrnpend = new FrmPoVsGRNPendDetails();
            ControlsMin();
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

        private void RbnBtnMatIss_Click_1(object sender, EventArgs e)
        {
            FrmMatReqVsIssue MatReqVsIssue = new FrmMatReqVsIssue();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            MatReqVsIssue.TopLevel = false;
            MatReqVsIssue.Parent = this.splitContainer1.Panel2;
            MatReqVsIssue.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(MatReqVsIssue);
            MatReqVsIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(MatReqVsIssue.Width)) / 2), 0);
            MatReqVsIssue.WindowState = FormWindowState.Normal;
            MatReqVsIssue.StartPosition = FormStartPosition.CenterParent;
            MatReqVsIssue.Show();
            MatReqVsIssue.BringToFront();
        }

        private void RbtnFrmGenMatIssue_Click_1(object sender, EventArgs e)
        {
            FrmGeneralMaterialIssue GenReqIss = new FrmGeneralMaterialIssue();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void RbtnFrmGenMatVsIssue_Click_1(object sender, EventArgs e)
        {
            FrmGeneralMaterialVsIssue GenReqIss = new FrmGeneralMaterialVsIssue();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void RbtnGenlMatReq_Click_1(object sender, EventArgs e)
        {
            FrmGeneralMaterialReq GenReqIss = new FrmGeneralMaterialReq();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void RbtnCustomerGrnVsDc_Click(object sender, EventArgs e)
        {
            CustomerGrnVsDcLedger GenReqIss = new CustomerGrnVsDcLedger();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void RbtnscwithoutJobcard_Click(object sender, EventArgs e)
        {
            FrmSubDcWithoutJobcard GenReqIss = new FrmSubDcWithoutJobcard();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();

        }

        private void rbtnScgrnwithoutjobcard_Click(object sender, EventArgs e)
        {
            FrmSCGrnWithoutJobcard GenReqIss = new FrmSCGrnWithoutJobcard();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void RbtnItemStockVsStagewisereport_Click(object sender, EventArgs e)
        {
            MdlAuto.Rpt = 0;
            FrmItemVsStageWiseReport GenReqIss = new FrmItemVsStageWiseReport();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();

        }

        private void RbtnPoVsGrnAgeingReport_Click(object sender, EventArgs e)
        {
            FrmPoVsGRNAgeing GenReqIss = new FrmPoVsGRNAgeing();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();
        }

        private void RbtnDisAssemblyIssue_Click(object sender, EventArgs e)
        {
            FrmDisAssembleIssue GenReqIss = new FrmDisAssembleIssue();
            splitContainer1.Panel2.Controls.Clear();
            GenReqIss.TopLevel = false;
            GenReqIss.Parent = this.splitContainer1.Panel2;
            GenReqIss.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenReqIss);
            GenReqIss.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenReqIss.Width)) / 2), 0);
            GenReqIss.WindowState = FormWindowState.Normal;
            GenReqIss.StartPosition = FormStartPosition.CenterParent;
            GenReqIss.Show();
            GenReqIss.BringToFront();

        }

        private void RbtnScheVsGRNPend_Click(object sender, EventArgs e)
        {
            FrmSupplierScheduleVsGRNPendDetails GenScheGRN = new FrmSupplierScheduleVsGRNPendDetails();
            splitContainer1.Panel2.Controls.Clear();
            GenScheGRN.TopLevel = false;
            GenScheGRN.Parent = this.splitContainer1.Panel2;
            GenScheGRN.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GenScheGRN);
            GenScheGRN.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GenScheGRN.Width)) / 2), 0);
            GenScheGRN.WindowState = FormWindowState.Normal;
            GenScheGRN.StartPosition = FormStartPosition.CenterParent;
            GenScheGRN.Show();
            GenScheGRN.BringToFront();
        }

        private void RbtnScheVsDc_Click(object sender, EventArgs e)
        {
            FrmSubContractorScheduleVsDCDetails SubcontractorDcSche = new FrmSubContractorScheduleVsDCDetails();
            splitContainer1.Panel2.Controls.Clear();
            SubcontractorDcSche.TopLevel = false;
            SubcontractorDcSche.Parent = this.splitContainer1.Panel2;
            SubcontractorDcSche.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubcontractorDcSche);
            SubcontractorDcSche.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubcontractorDcSche.Width)) / 2), 0);
            SubcontractorDcSche.WindowState = FormWindowState.Normal;
            SubcontractorDcSche.StartPosition = FormStartPosition.CenterParent;
            SubcontractorDcSche.Show();
            SubcontractorDcSche.BringToFront();
        }


        private void RbtnVendorScheSummary_Click(object sender, EventArgs e)
        {
            FrmVendorScheduleSummaryRep VendorSummary = new FrmVendorScheduleSummaryRep();
            splitContainer1.Panel2.Controls.Clear();
            VendorSummary.TopLevel = false;
            VendorSummary.Parent = this.splitContainer1.Panel2;
            VendorSummary.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(VendorSummary);
            VendorSummary.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(VendorSummary.Width)) / 2), 0);
            VendorSummary.WindowState = FormWindowState.Normal;
            VendorSummary.StartPosition = FormStartPosition.CenterParent;
            VendorSummary.Show();
            VendorSummary.BringToFront();
        }

        private void RbtnCustomizedReport_Click(object sender, EventArgs e)
        {
            FrmStoresCustomizedReporttMDI InvoiceItemGraph = new FrmStoresCustomizedReporttMDI();
            InvoiceItemGraph.WindowState = FormWindowState.Maximized;
            InvoiceItemGraph.Show();
            InvoiceItemGraph.BringToFront();
        }

        private void RbnSupGrnPendingRepots_Click(object sender, EventArgs e)
        {
            //MdlAuto.Rpt = 0;
            FrmGrnPendingDetails GrnPending = new FrmGrnPendingDetails();
            splitContainer1.Panel2.Controls.Clear();
            GrnPending.TopLevel = false;
            GrnPending.Parent = this.splitContainer1.Panel2;
            GrnPending.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GrnPending);
            GrnPending.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GrnPending.Width)) / 2), 0);
            GrnPending.WindowState = FormWindowState.Normal;
            GrnPending.StartPosition = FormStartPosition.CenterParent;
            GrnPending.Show();
            GrnPending.BringToFront();

        }

        private void RbtnSalesPending_Click(object sender, EventArgs e)
        {

            FrmStorePending GrnPending = new FrmStorePending();
            splitContainer1.Panel2.Controls.Clear();
            GrnPending.TopLevel = false;
            GrnPending.Parent = this.splitContainer1.Panel2;
            GrnPending.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(GrnPending);
            GrnPending.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(GrnPending.Width)) / 2), 0);
            GrnPending.WindowState = FormWindowState.Normal;
            GrnPending.StartPosition = FormStartPosition.CenterParent;
            GrnPending.Show();
            GrnPending.BringToFront();
        }

        private void RbtnNestling_Click(object sender, EventArgs e)
        {
            NestingTrans htmlNesting = new NestingTrans();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            htmlNesting.TopLevel = false;
            htmlNesting.Parent = this.splitContainer1.Panel2;
            htmlNesting.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(htmlNesting);
            htmlNesting.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(htmlNesting.Width)) / 2), 0);
            htmlNesting.WindowState = FormWindowState.Normal;
            htmlNesting.Show();
            htmlNesting.BringToFront();
        }

        private void RbtnFinalPrdIssue_Click(object sender, EventArgs e)
        {
             String itemdetails = SW.SWGet_Name("FinalProductIssue", "Tbl_StoresSettingScreen", "FinalProductIssue", "YES");
             if (itemdetails == "YES")
             {
                 RbtnFinalPrdIssue.Visible = true;
                 SW.SetFunctionalrights("Stores", "Final Product Issue");
                 FrmFinalProductIssue FinalProductIssue = new FrmFinalProductIssue();
                 ControlsMin();
                 splitContainer1.Panel2.Controls.Clear();
                 FinalProductIssue.TopLevel = false;
                 FinalProductIssue.Parent = this.splitContainer1.Panel2;
                 FinalProductIssue.Dock = DockStyle.None;
                 splitContainer1.Panel2.Controls.Add(FinalProductIssue);
                 FinalProductIssue.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FinalProductIssue.Width)) / 2), 0);
                 FinalProductIssue.WindowState = FormWindowState.Normal;
                 FinalProductIssue.Show();
                 FinalProductIssue.BringToFront();
             }
             else
             {
                 RbtnFinalPrdIssue.Visible = false;
             }
        }

        private void RbtnInventoryReport_Click(object sender, EventArgs e)
        {
            FrmInventoryRpt InventoryRpt = new FrmInventoryRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            InventoryRpt.TopLevel = false;
            InventoryRpt.Parent = this.splitContainer1.Panel2;
            InventoryRpt.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(InventoryRpt);
            InventoryRpt.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(InventoryRpt.Width)) / 2), 0);
            InventoryRpt.WindowState = FormWindowState.Normal;
            InventoryRpt.Show();
            InventoryRpt.BringToFront();
        }

        private void Rbtn_FinalProductIssueReport_Click(object sender, EventArgs e)
        {
            FinalProductIssueReport IssueReport = new FinalProductIssueReport();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            IssueReport.TopLevel = false;
            IssueReport.Parent = this.splitContainer1.Panel2;
            IssueReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IssueReport);
            IssueReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IssueReport.Width)) / 2), 0);
            IssueReport.WindowState = FormWindowState.Normal;
            IssueReport.Show();
            IssueReport.BringToFront();
        }

        private void rbtnDirectGateInward_Click(object sender, EventArgs e)
        {
            DirectGateInward IssueReport = new DirectGateInward();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            IssueReport.TopLevel = false;
            IssueReport.Parent = this.splitContainer1.Panel2;
            IssueReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IssueReport);
            IssueReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IssueReport.Width)) / 2), 0);
            IssueReport.WindowState = FormWindowState.Normal;
            IssueReport.Show();
            IssueReport.BringToFront();
        }

        private void rbtnGateInwardStatusRpt_Click(object sender, EventArgs e)
        {
            GateInwardStatusRpt IssueReport = new GateInwardStatusRpt();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            IssueReport.TopLevel = false;
            IssueReport.Parent = this.splitContainer1.Panel2;
            IssueReport.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(IssueReport);
            IssueReport.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(IssueReport.Width)) / 2), 0);
            IssueReport.WindowState = FormWindowState.Normal;
            IssueReport.Show();
            IssueReport.BringToFront();
        }

        private void Rbtn_SubcontractorVsGrnDetails_Click(object sender, EventArgs e)
        {
            FrmSubContractorScheduleVsGrnDetails SubContractorScheduleVsGrnDetails = new FrmSubContractorScheduleVsGrnDetails();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SubContractorScheduleVsGrnDetails.TopLevel = false;
            SubContractorScheduleVsGrnDetails.Parent = this.splitContainer1.Panel2;
            SubContractorScheduleVsGrnDetails.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SubContractorScheduleVsGrnDetails);
            SubContractorScheduleVsGrnDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SubContractorScheduleVsGrnDetails.Width)) / 2), 0);
            SubContractorScheduleVsGrnDetails.WindowState = FormWindowState.Normal;
            SubContractorScheduleVsGrnDetails.Show();
            SubContractorScheduleVsGrnDetails.BringToFront();
        }

        private void rbtnScReturnableCopyReport_Click(object sender, EventArgs e)
        {
            FrmScDcReturnableCopy FrmScDcReturnableCopy = new FrmScDcReturnableCopy();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FrmScDcReturnableCopy.TopLevel = false;
            FrmScDcReturnableCopy.Parent = this.splitContainer1.Panel2;
            FrmScDcReturnableCopy.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmScDcReturnableCopy);
            FrmScDcReturnableCopy.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmScDcReturnableCopy.Width)) / 2), 0);
            FrmScDcReturnableCopy.WindowState = FormWindowState.Normal;
            FrmScDcReturnableCopy.Show();
            FrmScDcReturnableCopy.BringToFront();
        }

        private void ribbonButton3_Click(object sender, EventArgs e)
        {
            FrmMaterial_Consuption FrmScDcReturnableCopy = new FrmMaterial_Consuption();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FrmScDcReturnableCopy.TopLevel = false;
            FrmScDcReturnableCopy.Parent = this.splitContainer1.Panel2;
            FrmScDcReturnableCopy.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FrmScDcReturnableCopy);
            FrmScDcReturnableCopy.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FrmScDcReturnableCopy.Width)) / 2), 0);
            FrmScDcReturnableCopy.WindowState = FormWindowState.Normal;
            FrmScDcReturnableCopy.Show();
            FrmScDcReturnableCopy.BringToFront();
        }

        private void FrmStoresMDInew_Click(object sender, EventArgs e)
        {
            
        }

        private void RbtnOverallTransactionItemwiseTracking_Click(object sender, EventArgs e)
        {
            OverallTransactionItemwiseTracking ItemwiseTracking = new OverallTransactionItemwiseTracking();
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ItemwiseTracking.TopLevel = false;
            ItemwiseTracking.Parent = this.splitContainer1.Panel2;
            ItemwiseTracking.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemwiseTracking);
            ItemwiseTracking.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemwiseTracking.Width)) / 2), 0);
            ItemwiseTracking.WindowState = FormWindowState.Normal;
            ItemwiseTracking.Show();
            ItemwiseTracking.BringToFront();

        }

        private void RbnStock_Click(object sender, EventArgs e)
        {

        }

        private void RgrpOrderProcessTransaction_DialogLauncherClick(object sender, EventArgs e)
        {

        }

        private void RbtnProductionLabelRpt_Click(object sender, EventArgs e)
        {

            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("LabelRpt", "PrdScdc", "Reports\\ProductionEntryReport.rpt", "ProductionNo", "Production No", "Reports\\ProductionEntryReport.rpt", "ProductionDate", "", 0, "ProductionDate", 0, 0, 0, "", "", "", "", 0, "Label Report", 1);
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

        private void SupplierLabelRpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ReportAssign("SupplierLabelRpt", "grnno", "Reports\\GrnLableReport.rpt", "inspno", "Insp No", "Reports\\GrnLableReport.rpt", "grnno", "", 0, "Grnno", 0, 0, 0, "itemname", "Part Name", "", "", 0, " Label Report", 1);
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

  

    
        

        }
    
}
