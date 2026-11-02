using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;


namespace SWOT_MFG
{
    public partial class CaliEntryReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       
        public CaliEntryReport()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbType.Text == "CalibrationAlert")
            {
                //Fill();
                LoadCaliAlert();
            }
            else if (CmbType.Text == "CalibrationSummary")
            {
                LoadCaliSummary();
            }
        }

        public void LoadCaliSummary()
        {
            try
            {
                
                GrdCaliEntryRpt.Rows.Count = 1;
                DataSet DS = new DataSet();
                DS = BL.SelectCaliEntryReport("CalibrationSummary", TxtLocationCode.Text, TxtCode.Text, MdlAuto.StrAccYear);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdCaliEntryRpt.Rows.Add();
                        GrdCaliEntryRpt[i + 1, 1] = DS.Tables[0].Rows[i]["Type"].ToString();
                        GrdCaliEntryRpt[i + 1, 2] = DS.Tables[0].Rows[i]["Code"].ToString();
                        GrdCaliEntryRpt[i + 1, 3] = DS.Tables[0].Rows[i]["Name"].ToString();
                        GrdCaliEntryRpt[i + 1, 4] = DS.Tables[0].Rows[i]["LeastCount"].ToString();
                        GrdCaliEntryRpt[i + 1, 5] = DS.Tables[0].Rows[i]["CaliFrequency"].ToString();
                        GrdCaliEntryRpt[i + 1, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CaliDate"]).ToString("dd/MM/yyyy");
                        GrdCaliEntryRpt[i + 1, 7] = Convert.ToDateTime(DS.Tables[0].Rows[i]["DueDate"]).ToString("dd/MM/yyyy");
                        GrdCaliEntryRpt[i + 1, 8] = DS.Tables[0].Rows[i]["InstrumentForCalibration"].ToString();

                        GrdCaliEntryRpt[i + 1, 9] = DS.Tables[0].Rows[i]["AcceptanceCriteriaGo"].ToString();
                        GrdCaliEntryRpt[i + 1, 10] = DS.Tables[0].Rows[i]["AcceptanceCriteriaNoGo"].ToString();
                        GrdCaliEntryRpt[i + 1, 11] = DS.Tables[0].Rows[i]["Wearlimit"].ToString();
                        GrdCaliEntryRpt[i + 1, 12] = DS.Tables[0].Rows[i]["ActualGoSize"].ToString();
                        GrdCaliEntryRpt[i + 1, 13] = DS.Tables[0].Rows[i]["ActualNoGoSize"].ToString();
                        GrdCaliEntryRpt[i + 1, 14] = DS.Tables[0].Rows[i]["ReportNo"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GrdCaliEntryRpt);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadCaliAlert()
        {
            try
            {
                GrdCaliEntryRpt.Cols.Count = 9;
                GrdCaliEntryRpt.Rows.Count = 1;
                DataSet DS = new DataSet();

                DS = BL.SelectCaliEntryReport("CalibrationAlert", TxtLocationCode.Text, TxtCode.Text, "");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    GrdCaliEntryRpt.Tree.Style = TreeStyleFlags.None;
                    GrdCaliEntryRpt.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdCaliEntryRpt.AllowDragging = AllowDraggingEnum.Both;
                    GrdCaliEntryRpt.AllowFreezing = AllowFreezingEnum.Both;
                    GrdCaliEntryRpt[0, 0] = "Type";
                    GrdCaliEntryRpt[0, 1] = "Code";
                    GrdCaliEntryRpt[0, 2] = "Name";
                    //GrdCaliEntryRpt[0, 3] = "Make";
                    //GrdCaliEntryRpt[0, 4] = "ItemCode";
                    //GrdCaliEntryRpt[0, 5] = "ItemName";
                    //GrdCaliEntryRpt[0, 6] = "LeastCount";
                    GrdCaliEntryRpt[0, 3] = "CaliFrequency";
                    GrdCaliEntryRpt[0, 4] = "DueDate";

                    GrdCaliEntryRpt.Cols[0].Width = 75;
                    GrdCaliEntryRpt.Cols[1].Width = 130;
                    GrdCaliEntryRpt.Cols[2].Width = 75;
                    GrdCaliEntryRpt.Cols[3].Width = 75;
                    GrdCaliEntryRpt.Cols[4].Width = 75;
                    //GrdCaliEntryRpt.Cols[5].Width = 75;
                    //GrdCaliEntryRpt.Cols[6].Width = 75;
                    //GrdCaliEntryRpt.Cols[7].Width = 120;
                    //GrdCaliEntryRpt.Cols[8].Width = 200;

                    int j = 0;
                    for (int i = 1; i <= DS.Tables[0].Rows.Count; i++)
                    {
                        GrdCaliEntryRpt.Rows.Add();
                        GrdCaliEntryRpt[i, 0] = DS.Tables[0].Rows[j]["Type"].ToString();
                        GrdCaliEntryRpt[i, 1] = DS.Tables[0].Rows[j]["Code"].ToString();
                        GrdCaliEntryRpt[i, 2] = DS.Tables[0].Rows[j]["Name"].ToString();
                        //GrdCaliEntryRpt[i, 3] = DS.Tables[0].Rows[j]["Make"].ToString();
                        //GrdCaliEntryRpt[i, 4] = DS.Tables[0].Rows[j]["ItemCode"].ToString();
                        //GrdCaliEntryRpt[i, 5] = DS.Tables[0].Rows[j]["ItemName"].ToString();
                        //GrdCaliEntryRpt[i, 6] = DS.Tables[0].Rows[j]["LeastCount"].ToString();
                        GrdCaliEntryRpt[i, 3] = DS.Tables[0].Rows[j]["DiffDate"].ToString();
                        if (!String.IsNullOrEmpty(DS.Tables[0].Rows[j]["DueDate"].ToString()))
                        {
                            GrdCaliEntryRpt[i, 4] = Convert.ToDateTime(DS.Tables[0].Rows[j]["DueDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdCaliEntryRpt[i, 4] = "";
                        }

                        j++;
                    }
                    SW.SWRowHeaderNocomp(GrdCaliEntryRpt);


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdCaliEntryRpt.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCode.Clear();
            TxtName.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {

                GrdCaliEntryRpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);

            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdCaliEntryRpt.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdCaliEntryRpt.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void Fill()
        {
            //GrdCaliEntryRpt.Rows.Count = 1;
            //DataSet DS = new DataSet();
            //DS = BL.SelectCaliEntryReport("Fill",TxtLocationCode.Text);
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        GrdCaliEntryRpt.Rows.Add();
            //        GrdCaliEntryRpt[i + 1, 1] = DS.Tables[0].Rows[i]["Type"].ToString();
            //        GrdCaliEntryRpt[i + 1, 2] = DS.Tables[0].Rows[i]["Code"].ToString();
            //        GrdCaliEntryRpt[i + 1, 3] = DS.Tables[0].Rows[i]["Name"].ToString();
            //        GrdCaliEntryRpt[i + 1, 4] = DS.Tables[0].Rows[i]["Code"].ToString();
            //        GrdCaliEntryRpt[i + 1, 5] = DS.Tables[0].Rows[i]["Name"].ToString();
            //        GrdCaliEntryRpt[i + 1, 6] = DS.Tables[0].Rows[i]["LeastCount"].ToString();
            //        GrdCaliEntryRpt[i + 1, 7] = DS.Tables[0].Rows[i]["CaliFrequency"].ToString();
            //        GrdCaliEntryRpt[i + 1, 8] = Convert.ToDateTime(DS.Tables[0].Rows[i]["DueDate"]).ToString("dd/MM/yyyy");
            //       // GrdCaliEntryRpt[i + 1, 9] = DS.Tables[0].Rows[i]["DiffDate"].ToString();
            //    }
            //    SW.SWRowHeaderNocomp(GrdCaliEntryRpt);
            //}
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                 case "Location":

                        if (CmbType.Text != "" && CmbType.Text != null)
                        {
                            if (CmbType.Text == "CalibrationSummary")
                            {
                                string str = "select distinct a.LocationCode,b.LocationName from Tbl_CaliEntry a,Tbl_Location b where a.LocationCode=b.LocationCode ";

                                if (TxtCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Code=" + "'" + TxtCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbType.Text == "CalibrationAlert")
                            {
                                string str = "select distinct a.LocationCode,b.LocationName from CaliEntryReport a,Tbl_Location b where a.LocationCode=b.LocationCode ";

                                if (TxtCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Code=" + "'" + TxtCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Code":

                        if (CmbType.Text != "" && CmbType.Text != null)
                        {
                            if (CmbType.Text == "CalibrationSummary")
                            {
                                string str = "select distinct a.Code,a.Name from Tbl_CaliEntry a,Tbl_Location b where a.LocationCode=b.LocationCode ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Code", "a.Code", "a.Name", this, "where", "Code", "Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbType.Text == "CalibrationAlert")
                            {
                                string str = "select distinct a.Code,a.Name from CaliEntryReport a,Tbl_Location b where a.LocationCode=b.LocationCode ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Code", "a.Code", "a.Name", this, "where", "Code", "Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
        
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CaliEntryRpt");
            FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        { 
            if (CmbType.Text != "")
            {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CaliEntryRpt");
                FrmV.Show(this);

            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {  if (CmbType.Text != "")
            {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CaliEntryRpt");
                FrmV.Show(this);
                e.Handled = true;

            }
            e.Handled = true;
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":                    
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
                    case "Code":
                    TxtCode.Text = FrmView.listvar;
                    TxtName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void TxtCode_DoubleClick(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                Callsearch("Code");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CaliEntryRpt");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtCode_KeyDown(object sender, KeyEventArgs e)
        { 
            if (CmbType.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Code");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CaliEntryRpt");
                    FrmV.Show(this);

                }
                else
                {
                    e.SuppressKeyPress = false; 
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtCode_KeyPress(object sender, KeyPressEventArgs e)
        {  
            
            if (CmbType.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Code");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CaliEntryRpt");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void GrdCaliEntryRpt_Click(object sender, EventArgs e)
        {

        }
    }
}
