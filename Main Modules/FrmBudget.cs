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
    public partial class FrmBudget : Form
    {

        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        FrmRepNew RepNew = new FrmRepNew();
        //FrmBudgetMainGroupMaster BudgetMain = new FrmBudgetMainGroupMaster();
        //FrmBudgetGroupMaster BudgetGroup = new FrmBudgetGroupMaster();
        //FrmBudgetSubGroupMaster BudSubGroup = new FrmBudgetSubGroupMaster();
        //FrmRecordDetails RecordDetails = new FrmRecordDetails();
        
        private int childFormNumber = 0;

        public FrmBudget()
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

        //private void CutToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //}

        //private void CopyToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //}

        //private void PasteToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //}

        //private void ToolBarToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    toolStrip.Visible = toolBarToolStripMenuItem.Checked;
        //}

        //private void StatusBarToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    statusStrip.Visible = statusBarToolStripMenuItem.Checked;
        //}

        //private void CascadeToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    LayoutMdi(MdiLayout.Cascade);
        //}

        //private void TileVerticalToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    LayoutMdi(MdiLayout.TileVertical);
        //}

        //private void TileHorizontalToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    LayoutMdi(MdiLayout.TileHorizontal);
        //}

        //private void ArrangeIconsToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    LayoutMdi(MdiLayout.ArrangeIcons);
        //}

        //private void CloseAllToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    foreach (Form childForm in MdiChildren)
        //    {
        //        childForm.Close();
        //    }
        //}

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
                for (int i = 0; i <= RbnRandD.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnRandD.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton) || RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton)) ;
                        {
                            try
                            {
                                string name = RbnRandD.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnRandD.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception ex)
                            {
                                //Do Nothing
                            }
                        }
                    }
                }

                       
                ////*** Loading Transaction Tab Icons
                //for (int i = 0; i <= RgrpOrderProcessTransaction  .Items.Count - 1; i++)
                //{
                //    if (RgrpOrderProcessTransaction.Items[i].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) ;
                //    {
                //        try
                //        {
                //            string name = RgrpOrderProcessTransaction.Items[i].Name;
                            
                //            name = name.Substring(4, name.Length - 4);
                //            RgrpOrderProcessTransaction.Items[i].LargeImage = new Bitmap(aPath + name + ".png");
                //        }
                //        catch (Exception ex)
                //        {
                //            //Do Nothing
                //        }

                //    }

              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void FrmExcise_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "ISMART -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnRandD.Height-8);
            LoadIcons();
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }

        private void SetVisibleMenu()
        {
            for (int i = 0; i <= RbnRandD.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnRandD.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        RbnRandD.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {
                        RbnRandD.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                    else if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        RbnRandD.Tabs[i].Groups[0].Items[j].Visible = false;
                    }
                }
            }
            SetVisibleTrue();
        }

        private void SetVisibleTrue()
        {
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "Budget", "");
            for (int i = 0; i <= RbnRandD.Tabs.Count - 1; i++)
            {
                for (int j = 0; j <= RbnRandD.Tabs[i].Groups[0].Items.Count - 1; j++)
                {
                    if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton))
                    {
                        string TagValue = Convert.ToString(RbnRandD.Tabs[i].Groups[0].Items[j].Tag);
                        bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                        if (exists)
                        {
                            RbnRandD.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                    else if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSplitButton))
                    {

                    }
                    else if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonSeparator))
                    {
                        if (RbnRandD.Tabs[i].Groups[0].Items[j - 1].Visible == true)
                        {
                            RbnRandD.Tabs[i].Groups[0].Items[j].Visible = true;
                        }
                    }
                }
            }
        }
        private void ControlsMin()
        {            
            RepNew.Hide();
            //ItemSpec.Hide();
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
            MdlAuto.StrAccYear = AccountYear;
        }

        private void FrmExcise_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmBudget_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;   
            this.Text = "ISMART -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnRandD.Height-8);
            LoadIcons();
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                SetVisibleMenu();
            }
        }

        private void FrmBudget_FormClosing(object sender, FormClosingEventArgs e)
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

        private void rbnbtnBudgetMain_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ////BudgetMain.TopLevel = false;
            ////BudgetMain.Parent = this.splitContainer1.Panel2;
            ////BudgetMain.Dock = DockStyle.None;
            ////splitContainer1.Panel2.Controls.Add(BudgetMain);
            ////BudgetMain.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BudgetMain.Width)) / 2), 0);
            ////BudgetMain.WindowState = FormWindowState.Normal;
            ////BudgetMain.StartPosition = FormStartPosition.CenterParent;
            ////BudgetMain.Show();
            ////BudgetMain.BringToFront();
        }

        private void rbnbtnBudgetGroup_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ////BudgetGroup.TopLevel = false;
            ////BudgetGroup.Parent = this.splitContainer1.Panel2;
            ////BudgetGroup.Dock = DockStyle.None;
            ////splitContainer1.Panel2.Controls.Add(BudgetGroup);
            ////BudgetGroup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BudgetGroup.Width)) / 2), 0);
            ////BudgetGroup.WindowState = FormWindowState.Normal;
            ////BudgetGroup.StartPosition = FormStartPosition.CenterParent;
            ////BudgetGroup.Show();
            ////BudgetGroup.BringToFront();
        }

        private void rbnbtnBudSubGroup_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ////BudSubGroup.TopLevel = false;
            ////BudSubGroup.Parent = this.splitContainer1.Panel2;
            ////BudSubGroup.Dock = DockStyle.None;
            ////splitContainer1.Panel2.Controls.Add(BudSubGroup);
            ////BudSubGroup.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BudSubGroup.Width)) / 2), 0);
            ////BudSubGroup.WindowState = FormWindowState.Normal;
            ////BudSubGroup.StartPosition = FormStartPosition.CenterParent;
            ////BudSubGroup.Show();
            ////BudSubGroup.BringToFront();
        }

        private void rbnbtnRecordDet_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ////RecordDetails.TopLevel = false;
            ////RecordDetails.Parent = this.splitContainer1.Panel2;
            ////RecordDetails.Dock = DockStyle.None;
            ////splitContainer1.Panel2.Controls.Add(RecordDetails);
            ////RecordDetails.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RecordDetails.Width)) / 2), 0);
            ////RecordDetails.WindowState = FormWindowState.Normal;
            ////RecordDetails.StartPosition = FormStartPosition.CenterParent;
            ////RecordDetails.Show();
            ////RecordDetails.BringToFront();
        }

        private void rbnbtnBudgetProposal_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmBudgetProposal CSVsExp = new FrmBudgetProposal();
            splitContainer1.Panel2.Controls.Clear();
            CSVsExp.TopLevel = false;
            CSVsExp.Parent = this.splitContainer1.Panel2;
            CSVsExp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CSVsExp);
            CSVsExp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CSVsExp.Width)) / 2), 0);
            CSVsExp.WindowState = FormWindowState.Normal;
            CSVsExp.StartPosition = FormStartPosition.CenterParent;
            CSVsExp.Show();
            CSVsExp.BringToFront();
  }

        private void RbtnCSVsExpenses_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmCostcenteVsExpenseMap CSVsExp = new FrmCostcenteVsExpenseMap();
            splitContainer1.Panel2.Controls.Clear();
            CSVsExp.TopLevel = false;
            CSVsExp.Parent = this.splitContainer1.Panel2;
            CSVsExp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CSVsExp);
            CSVsExp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CSVsExp.Width)) / 2), 0);
            CSVsExp.WindowState = FormWindowState.Normal;
            CSVsExp.StartPosition = FormStartPosition.CenterParent;
            CSVsExp.Show();
            CSVsExp.BringToFront();
        }

        private void ribbonTransaction_DialogLauncherClick(object sender, EventArgs e)
        {

        }

        private void ribbonButton1_Click(object sender, EventArgs e)
        {
            ControlsMin();
            FrmExpenseMapping CSVsExp = new FrmExpenseMapping();
            splitContainer1.Panel2.Controls.Clear();
            CSVsExp.TopLevel = false;
            CSVsExp.Parent = this.splitContainer1.Panel2;
            CSVsExp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CSVsExp);
            CSVsExp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CSVsExp.Width)) / 2), 0);
            CSVsExp.WindowState = FormWindowState.Normal;
            CSVsExp.StartPosition = FormStartPosition.CenterParent;
            CSVsExp.Show();
            CSVsExp.BringToFront();

        }

        private void RbtnLedgerMapping_Click(object sender, EventArgs e)
        {

            ControlsMin();
            FrmLedgerMapping CSVsExp = new FrmLedgerMapping();
            splitContainer1.Panel2.Controls.Clear();
            CSVsExp.TopLevel = false;
            CSVsExp.Parent = this.splitContainer1.Panel2;
            CSVsExp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(CSVsExp);
            CSVsExp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(CSVsExp.Width)) / 2), 0);
            CSVsExp.WindowState = FormWindowState.Normal;
            CSVsExp.StartPosition = FormStartPosition.CenterParent;
            CSVsExp.Show();
            CSVsExp.BringToFront();

        }        
    }
}
