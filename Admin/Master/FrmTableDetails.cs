using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmTableDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmTableDetails()
        {
            InitializeComponent();
        }

        private void FrmTableDetails_Load(object sender, EventArgs e)
        {
            //SW.SetFunctionalrights("Admin", "Table Details");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbModule.SelectedIndex = -1;
            CmbType.SelectedIndex = -1;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                //if (CmbModule.Text == "")
                //{
                //    MessageBox.Show("Module Should not be empty");
                //    return;
                //}
                LoadReport();
                GridTableDetails.AllowSorting = AllowSortingEnum.None;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            //SW.SetFunctionalrights("Admin", "Table Details");
            CmbModule.SelectedIndex = -1;
            CmbType.SelectedIndex = -1;
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GridTableDetails.DataSource = null;
            
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridTableDetails.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        private void LoadReport()
        {
            GridTableDetails.DataSource = null;
            GridTableDetails.Clear();
            GridTableDetails.AllowMerging = AllowMergingEnum.Free;
            GridTableDetails.Rows = 0;
            GridTableDetails.Rows = 1;
            GridTableDetails.FixedRows = 1;
            int ColsCount = 6;
            GridTableDetails.Cols = ColsCount;
            GridTableDetails.WordWrap = true;

            //GridTableDetails[0, 0] = "S.No";
            //GridTableDetails[0, 1] = "Type";
            //GridTableDetails[0, 2] = "Screen Name";
            //GridTableDetails[0, 3] = "No.Of Entries";
            //GridTableDetails[0, 4] = "MinDate";
            //GridTableDetails[0, 5] = "MaxDate";

            DataTable dt = new DataTable();
            if (CmbModule.Text == "" && CmbType.Text == "")
            {
                dt = BL.TableDetails(CmbModule.Text, CmbType.Text, DTP1.Text, DTP2.Text, "All");
            }
            else if (CmbModule.Text != "" && CmbType.Text == "")
            {
                dt = BL.TableDetails(CmbModule.Text, CmbType.Text, DTP1.Text, DTP2.Text, "TableDetails");
            }
            else if (CmbModule.Text != "" && CmbType.Text == "Master")
            {
                dt = BL.TableDetails(CmbModule.Text, CmbType.Text, DTP1.Text, DTP2.Text, "Master");
            }
            else if (CmbModule.Text != "" && CmbType.Text == "Transcation")
            {
                dt = BL.TableDetails(CmbModule.Text, CmbType.Text, DTP1.Text, DTP2.Text, "Transcation");
            }
            else if (CmbModule.Text == "" && CmbType.Text == "Master")
            {
                dt = BL.TableDetails(CmbModule.Text, CmbType.Text, DTP1.Text, DTP2.Text, "AllMaster");
            }
            else if (CmbModule.Text == "" && CmbType.Text == "Transcation")
            {
                dt = BL.TableDetails(CmbModule.Text, CmbType.Text, DTP1.Text, DTP2.Text, "AllTranscation");
            }

            int row = dt.Rows.Count;
            if (row > 0)
            {
                GridTableDetails.DataSource = dt;
                SW.SWRowHeaderNocomp(GridTableDetails);
                GridTableDetails[0, 0] = "SI.No";
                GridTableDetails.AutoSizeCols();
            }
            else
            {
                MessageBox.Show("No Records Found");
                //GridTableDetails.Refresh();
            }
      
        }
    }
}
