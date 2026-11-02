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
    public partial class FrmTaskMDInew : Form
    {
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();


        FrmRepNew Repnew = new FrmRepNew();
        FrmReport Report = new FrmReport();


        public FrmTaskMDInew()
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

        private void FrmTaskMDInew_FormClosing(object sender, FormClosingEventArgs e)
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
                //foreach (Control ReportControls in this.splitContainer1.Panel2.Controls)
                //{
                //    if (ReportControls.Name == "FrmReport")
                //    {
                //        this.splitContainer1.Panel2.Controls.Clear();
                //    }
                //}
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

        private void FrmTaskMDInew_Load(object sender, EventArgs e)
        {
            this.splitContainer1.Panel2.AutoScroll = true;
            this.Text = "Task -" + MdlAuto.StrAccYear;
            splitContainer1.SplitterDistance = (RbnPurchase.Height - 8);
            LoadIcons();
            LblDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRev.Text = MdlAuto.ini_Version;
        }

        private void RbtnTaskEntry_Click(object sender, EventArgs e)
        {
            TaskEntry TaskEntry = new TaskEntry();
            splitContainer1.Panel2.Controls.Clear();
            TaskEntry.TopLevel = false;
            TaskEntry.Parent = this.splitContainer1.Panel2;
            TaskEntry.Dock = DockStyle.None;
            splitContainer1.Panel2.Controls.Add(TaskEntry);
            TaskEntry.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(TaskEntry.Width)) / 2), 0);
            TaskEntry.WindowState = FormWindowState.Normal;
            TaskEntry.StartPosition = FormStartPosition.CenterParent;
            TaskEntry.Show();
            TaskEntry.BringToFront();
        }





    }
}