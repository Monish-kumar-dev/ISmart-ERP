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
    public partial class FrmRandMDInew : Form
    {
        DataTable Dt = new DataTable();
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        FrmRepNew RepNew = new FrmRepNew();
        //Master//
        FrmItemSpec ItemSpec = new FrmItemSpec();
        frmFlowProcess FlowProcess = new frmFlowProcess();
        FrmOperation Operation = new FrmOperation();
        FrmBom BOM = new FrmBom();
        FrmMould Mould = new FrmMould();
        //Transaction//
        FrmPurIndent PurIndent = new FrmPurIndent();
        FrmRandDSupEnq SuppEnq = new FrmRandDSupEnq();
        FrmRandDSupQuot SuppQuot = new FrmRandDSupQuot();
        FrmRandDPOSupplier SupplierPo = new FrmRandDPOSupplier();
        FrmRandDSuppPOAmd SuppPOAmd = new FrmRandDSuppPOAmd();
        FrmRnDSupSch POSchedule = new FrmRnDSupSch();
        FrmSupSchPOAmd POScheduleAmd = new FrmSupSchPOAmd();
        FrmRnDSupGrn RnDSupGrn = new FrmRnDSupGrn();
        FrmRnDRecInsp RnDRecInsp = new FrmRnDRecInsp();
        FrmRnDJobOrder JobOrder = new FrmRnDJobOrder();
        FrmRnDJobCard JobCard = new FrmRnDJobCard();
        FrmRnDJobInitiationNote JobInitNote = new FrmRnDJobInitiationNote();
        FrmFlowProcessApproval FlowProcessApproval = new FrmFlowProcessApproval();

        private int childFormNumber = 0;

        public FrmRandMDInew()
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
                for (int i = 0; i <= RbnRandD.Tabs.Count - 1; i++)
                {

                    for (int j = 0; j <= RbnRandD.Tabs[i].Groups[0].Items.Count - 1; j++)
                    {
                        if (RbnRandD.Tabs[i].Groups[0].Items[j].GetType() == typeof(C1.Win.C1Ribbon.RibbonButton)) ;
                        {
                            try
                            {
                                string name = RbnRandD.Tabs[i].Groups[0].Items[j].Name;

                                name = name.Substring(4, name.Length - 4);
                                RbnRandD.Tabs[i].Groups[0].Items[j].LargeImage = new Bitmap(aPath + name + ".png");
                            }
                            catch (Exception ex)
                            {
                               // MessageBox.Show(ex.ToString());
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

        private void FrmRandMDInew_Load(object sender, EventArgs e)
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
            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "R & D", "");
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
            ItemSpec.Hide();
            FlowProcess.Hide();
            BOM.Hide();
            Operation.Hide();
            PurIndent.Hide();
            SuppEnq.Hide();
            SuppQuot.Hide();
            SupplierPo.Hide();
            SuppPOAmd.Hide();
            POSchedule.Hide();
            RnDSupGrn.Hide();
            RnDRecInsp.Hide();
            JobOrder.Hide();
            JobCard.Hide();
            JobInitNote.Hide();
            Mould.Hide();
        }

        private void FrmOrderProcessMDI_Load(object sender, EventArgs e)
        {
            //splitContainer1.Panel1.Height = 143;
            //ribbon1.Height = 143;
            //this.splitContainer1.Panel1.AutoScroll = false;
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "ISMART -" + MdlAuto.StrAccYear;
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

        private void FrmRandMDInew_FormClosing(object sender, FormClosingEventArgs e)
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

        private void tbtnItemSpeci_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            ItemSpec.TopLevel = false;
            ItemSpec.Parent = this.splitContainer1.Panel2;
            ItemSpec.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(ItemSpec);
            ItemSpec.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(ItemSpec.Width)) / 2), 0);
            ItemSpec.WindowState = FormWindowState.Normal;
            ItemSpec.StartPosition = FormStartPosition.CenterParent;
            ItemSpec.Show();
            ItemSpec.BringToFront();
        }

        private void RbtnFlowProcess_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "R & D";
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FlowProcess.TopLevel = false;
            FlowProcess.Parent = this.splitContainer1.Panel2;
            FlowProcess.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FlowProcess);
            FlowProcess.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FlowProcess.Width)) / 2), 0);
            FlowProcess.WindowState = FormWindowState.Normal;
            FlowProcess.StartPosition = FormStartPosition.CenterParent;
            FlowProcess.Show();
            FlowProcess.BringToFront();
        }

        private void rbnbtnOperation_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "R & D";
            ControlsMin();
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

        private void rbnbtnPurchIndent_Click(object sender, EventArgs e)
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

        private void rbnbtnBOM_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "R & D";
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            BOM.TopLevel = false;
            BOM.Parent = this.splitContainer1.Panel2;
            BOM.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(BOM);
            BOM.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(BOM.Width)) / 2), 0);
            BOM.WindowState = FormWindowState.Normal;
            BOM.StartPosition = FormStartPosition.CenterParent;
            BOM.Show();
            BOM.BringToFront();
        }

        private void rbnbtnSupplierEnq_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SuppEnq.TopLevel = false;
            SuppEnq.Parent = this.splitContainer1.Panel2;
            SuppEnq.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SuppEnq);
            SuppEnq.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SuppEnq.Width)) / 2), 0);
            SuppEnq.WindowState = FormWindowState.Normal;
            SuppEnq.StartPosition = FormStartPosition.CenterParent;
            SuppEnq.Show();
            SuppEnq.BringToFront();
        }

        private void rbnbtnSupQuot_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SuppQuot.TopLevel = false;
            SuppQuot.Parent = this.splitContainer1.Panel2;
            SuppQuot.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SuppQuot);
            SuppQuot.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SuppQuot.Width)) / 2), 0);
            SuppQuot.WindowState = FormWindowState.Normal;
            SuppQuot.StartPosition = FormStartPosition.CenterParent;
            SuppQuot.Show();
            SuppQuot.BringToFront();
        }

        private void rbnbtnSuppPO_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            SupplierPo.TopLevel = false;
            SupplierPo.Parent = this.splitContainer1.Panel2;
            SupplierPo.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(SupplierPo);
            SupplierPo.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SupplierPo.Width)) / 2), 0);
            SupplierPo.WindowState = FormWindowState.Normal;
            SupplierPo.StartPosition = FormStartPosition.CenterParent;
            SupplierPo.Show();
            SupplierPo.BringToFront();
        }

        private void rbnbtnSuppPOAmd_Click(object sender, EventArgs e)
        {
            ControlsMin();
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

        private void rbnbtnPOSchedule_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            POSchedule.TopLevel = false;
            POSchedule.Parent = this.splitContainer1.Panel2;
            POSchedule.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(POSchedule);
            POSchedule.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(POSchedule.Width)) / 2), 0);
            POSchedule.WindowState = FormWindowState.Normal;
            POSchedule.StartPosition = FormStartPosition.CenterParent;
            POSchedule.Show();
            POSchedule.BringToFront();
        }

        private void rbnbtnPOAmdSch_Click(object sender, EventArgs e)
        {            
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            POScheduleAmd.TopLevel = false;
            POScheduleAmd.Parent = this.splitContainer1.Panel2;
            POScheduleAmd.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(POScheduleAmd);
            POScheduleAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(POScheduleAmd.Width)) / 2), 0);
            POScheduleAmd.WindowState = FormWindowState.Normal;
            POScheduleAmd.StartPosition = FormStartPosition.CenterParent;
            POScheduleAmd.Show();
            POScheduleAmd.BringToFront();
        }

        private void rbnbtnSupGRN_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RnDSupGrn.TopLevel = false;
            RnDSupGrn.Parent = this.splitContainer1.Panel2;
            RnDSupGrn.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RnDSupGrn);
            RnDSupGrn.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RnDSupGrn.Width)) / 2), 0);
            RnDSupGrn.WindowState = FormWindowState.Normal;
            RnDSupGrn.StartPosition = FormStartPosition.CenterParent;
            RnDSupGrn.Show();
            RnDSupGrn.BringToFront();
        }

        private void rbnbtnSuppInsp_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RnDRecInsp.TopLevel = false;
            RnDRecInsp.Parent = this.splitContainer1.Panel2;
            RnDRecInsp.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(RnDRecInsp);
            RnDRecInsp.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(RnDRecInsp.Width)) / 2), 0);
            RnDRecInsp.WindowState = FormWindowState.Normal;
            RnDRecInsp.StartPosition = FormStartPosition.CenterParent;
            RnDRecInsp.Show();
            RnDRecInsp.BringToFront();
        }

        private void rbnbtnJobOrder_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            JobOrder.TopLevel = false;
            JobOrder.Parent = this.splitContainer1.Panel2;
            JobOrder.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobOrder);
            JobOrder.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobOrder.Width)) / 2), 0);
            JobOrder.WindowState = FormWindowState.Normal;
            JobOrder.StartPosition = FormStartPosition.CenterParent;
            JobOrder.Show();
            JobOrder.BringToFront();
        }

        private void tbnbtnJobCard_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            JobCard.TopLevel = false;
            JobCard.Parent = this.splitContainer1.Panel2;
            JobCard.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobCard);
            JobCard.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobCard.Width)) / 2), 0);
            JobCard.WindowState = FormWindowState.Normal;
            JobCard.StartPosition = FormStartPosition.CenterParent;
            JobCard.Show();
            JobCard.BringToFront();
        }

        private void rbnbtnJobInitNote_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            JobInitNote.TopLevel = false;
            JobInitNote.Parent = this.splitContainer1.Panel2;
            JobInitNote.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(JobInitNote);
            JobInitNote.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(JobInitNote.Width)) / 2), 0);
            JobInitNote.WindowState = FormWindowState.Normal;
            JobInitNote.StartPosition = FormStartPosition.CenterParent;
            JobInitNote.Show();
            JobInitNote.BringToFront();
        }

        private void rbnbtnPurIndent_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RepNewAssign("PurIndent", "Tbl_PurIndentHd", "Reports\\PurIndentTran.rpt", "Indent_No", "Indent No", "Reports\\PurIndentTran.rpt", "Indent_Dt", "Indent Date", 0, "", 0, 0, 0, "", "", "", "", 1, "Purchase Indent Note", 1, "Accyr");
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

        private void rbnbtnPORpt_Click(object sender, EventArgs e)
        {
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            RepNewAssign("RnDSupplierPO", "Tbl_RnDPOSupplierHd", "Reports\\RnDSuppPoTrans.rpt", "PoNo", "Purchase Order No", "Reports\\RnDSuppPoTrans.rpt", "PoDate", "Purchase Order Date", 0, "", 0, 0, 0, "", "", "", "", 0, "Purchase Order", 1, "Accyear");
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

        private void rbnbtnMould_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "R & D";
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            Mould.TopLevel = false;
            Mould.Parent = this.splitContainer1.Panel2;
            Mould.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(Mould);
            Mould.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Mould.Width)) / 2), 0);
            Mould.WindowState = FormWindowState.Normal;
            Mould.StartPosition = FormStartPosition.CenterParent;
            Mould.Show();
            Mould.BringToFront();
        }

        private void rbnbtnFlowApp_Click(object sender, EventArgs e)
        {
            MdlAuto.ModuleName = "R & D";
            ControlsMin();
            splitContainer1.Panel2.Controls.Clear();
            FlowProcessApproval.TopLevel = false;
            FlowProcessApproval.Parent = this.splitContainer1.Panel2;
            FlowProcessApproval.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(FlowProcessApproval);
            FlowProcessApproval.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(FlowProcessApproval.Width)) / 2), 0);
            FlowProcessApproval.WindowState = FormWindowState.Normal;
            FlowProcessApproval.StartPosition = FormStartPosition.CenterParent;
            FlowProcessApproval.Show();
            FlowProcessApproval.BringToFront();
        }      
        
          
    }
}
