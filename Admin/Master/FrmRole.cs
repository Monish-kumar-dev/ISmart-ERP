using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmRoll : Form
    {

        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmRoll()
        {
            InitializeComponent();
        }

        private void FrmIncentiveReport_Load(object sender, EventArgs e)
        {
            DTP.Text = Convert.ToString(DateTime.Now);

            DataTable dt1 = null;
            dt1 = BL.Role(null, "Department");

            DataRow dr = dt1.NewRow();
            dr["DepartmentName"] = "Select";
            dr["DepartmentCode"] = 0;
            dt1.Rows.InsertAt(dr, 0);

            comboBox1.DataSource = dt1;
            comboBox1.ValueMember = "DepartmentCode";
            comboBox1.DisplayMember = "DepartmentName";
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                //flxIncentive.DataSource = null;
                //flxIncentive.Rows.Count = 1;
                //DataTable DT = new DataTable();
                //DataTable DT1 = new DataTable();
                //DT1 = BL.Roll(comboBox1.Text, "Employee");
                //DT = BL.Roll(comboBox1.Text, "Process");
                //flxIncentive.AllowDragging = AllowDraggingEnum.Both;
                //flxIncentive.AllowFreezing = AllowFreezingEnum.Both;
                //if (DT.Rows.Count > 0 && DT1.Rows.Count > 0)
                //{
                //    //Cursor.Current = Cursors.WaitCursor;
                //    //flxIncentive.DataSource = DT;
                //    flxIncentive[0, 0] = "SI No";
                //    flxIncentive[0, 1] = "Employee Code";
                //    flxIncentive[0, 2] = "Employee Name";
                //    flxIncentive[0, 3] = "User Name";
                //    flxIncentive[0, 4] = "Role Name";
                //    flxIncentive[0, 5] = "Module Type";
                //    flxIncentive[0, 6] = "Screen Name";
                //    flxIncentive[0, 7] = "All Rights";
                //    flxIncentive[0, 8] = "Add";
                //    flxIncentive[0, 9] = "Edit";
                //    flxIncentive[0, 10] = "View";
                //    flxIncentive[0, 11] = "Delete";

                //    for (int i = 0; i < DT1.Rows.Count; i++)
                //    {
                //        flxIncentive.Rows.Add();
                //        flxIncentive[flxIncentive.Rows.Count - 1, 1] = DT1.Rows[i]["EmployeeCode"].ToString();
                //        flxIncentive[flxIncentive.Rows.Count - 1, 2] = DT1.Rows[i]["EmployeeName"].ToString();
                //        flxIncentive[flxIncentive.Rows.Count - 1, 3] = DT1.Rows[i]["UserName"].ToString();
                //        flxIncentive[flxIncentive.Rows.Count - 1, 4] = DT1.Rows[i]["RoleName"].ToString();
                //        //for (int j = 0; j < DT1.Rows.Count; j++)
                //        //{
                //        Cursor.Current = Cursors.WaitCursor;
                //        var Results = from Row in DT.AsEnumerable()
                //                      where Row.Field<string>("EmployeeCode") == Convert.ToString(flxIncentive[flxIncentive.Rows.Count - 1, 1].ToString())
                //                      select Row;
                //        DataTable Found1 = new DataTable();
                //        if (Results.Any())
                //        {
                //            Found1 = Results.CopyToDataTable();
                //        }
                //        if (Found1.Rows.Count > 0)
                //        {
                //            for (int j = 0; j < Found1.Rows.Count; j++)
                //            {
                //                flxIncentive.Rows.Add();
                //                flxIncentive[flxIncentive.Rows.Count - 1, 5] = Found1.Rows[j]["ModuleType"].ToString();
                //                flxIncentive[flxIncentive.Rows.Count - 1, 6] = Found1.Rows[j]["ScreenName"].ToString();
                //                flxIncentive[flxIncentive.Rows.Count - 1, 7] = Found1.Rows[j]["AllRights"].ToString();
                //                flxIncentive[flxIncentive.Rows.Count - 1, 8] = Found1.Rows[j]["Add"].ToString();
                //                flxIncentive[flxIncentive.Rows.Count - 1, 9] = Found1.Rows[j]["Edit"].ToString();
                //                flxIncentive[flxIncentive.Rows.Count - 1, 10] = Found1.Rows[j]["View"].ToString();
                //                flxIncentive[flxIncentive.Rows.Count - 1, 11] = Found1.Rows[j]["Delete"].ToString();
                //            }
                //        }
                //    }
                //    //}
                //}
                //else
                //{
                //    MessageBox.Show("No Records Found", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //    return;
                //}
                //flxIncentive.Cols[0].AllowMerging = true;
                //flxIncentive.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //flxIncentive.Cols[1].AllowMerging = true;
                //flxIncentive.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //flxIncentive.Cols[2].AllowMerging = true;
                //flxIncentive.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //flxIncentive.Cols[3].AllowMerging = true;
                //flxIncentive.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //flxIncentive.Cols[4].AllowMerging = true;
                //flxIncentive.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //flxIncentive.Cols[5].AllowMerging = true;
                //flxIncentive.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //flxIncentive.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                //flxIncentive.AutoSizeCols();
                //SW.SWRowHeaderNocomp(flxIncentive);
                //flxIncentive.AllowEditing = false;
                //flxIncentive.AllowSorting = AllowSortingEnum.None;



                flxIncentive.Rows.Count = 1;
                DataTable DT = new DataTable();
                DataTable DT1 = new DataTable();
                DT = BL.Role(comboBox1.Text, "Employee");
                DT1 = BL.Role(comboBox1.Text, "Process");
                flxIncentive.Tree.Style = TreeStyleFlags.CompleteLeaf;
                flxIncentive.Tree.Column = 0;
                //set merging, dragging and freezing permissions
                flxIncentive.AllowMerging = AllowMergingEnum.FixedOnly;
                if (DT1.Rows.Count > 0)
                {
                    //Cursor.Current = Cursors.WaitCursor;
                    //flxIncentive.DataSource = DT;
                    flxIncentive[0, 0] = "Role Name";
                    flxIncentive[0, 1] = "Employee Code";
                    flxIncentive[0, 2] = "Employee Name";
                    flxIncentive[0, 3] = "User Name";
                    flxIncentive[0, 4] = "Module";
                    flxIncentive[0, 5] = "Module Type";
                    flxIncentive[0, 6] = "Screen Name";
                    flxIncentive[0, 7] = "All Rights";
                    flxIncentive[0, 8] = "Add";
                    flxIncentive[0, 9] = "Edit";
                    flxIncentive[0, 10] = "View";
                    flxIncentive[0, 11] = "Delete";



                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                       

                        

                        Cursor.Current = Cursors.WaitCursor;
                        var Results = from Row in DT1.AsEnumerable()
                                      where Row.Field<string>("EmployeeCode") == Convert.ToString(DT.Rows[i]["EmployeeCode"].ToString())
                                      select Row;
                        DataTable Found1 = new DataTable();
                        if (Results.Any())
                        {
                            Found1 = Results.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            for (int j = 0; j < Found1.Rows.Count; j++)
                            {
                                flxIncentive.Rows.Add();
                                flxIncentive[flxIncentive.Rows.Count - 1, 0] = Found1.Rows[j]["RoleName"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 1] = Found1.Rows[j]["EmployeeCode"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 2] = Found1.Rows[j]["EmployeeName"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 3] = Found1.Rows[j]["UserName"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 4] = Found1.Rows[j]["ModuleDescription"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 5] = Found1.Rows[j]["ModuleType"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 6] = Found1.Rows[j]["ScreenName"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 7] = Found1.Rows[j]["AllRights"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 8] = Found1.Rows[j]["Add"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 9] = Found1.Rows[j]["Edit"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 10] = Found1.Rows[j]["View"].ToString();
                                flxIncentive[flxIncentive.Rows.Count - 1, 11] = Found1.Rows[j]["Delete"].ToString();

                                for (int k = 6; k < flxIncentive.Cols.Count; k++)
                                {
                                    
                                    if (i % 2 == 0)
                                    {
                                        C1.Win.C1FlexGrid.CellStyle cs = 
                                            this.flxIncentive.Styles.Add("test");
                                        cs.BackColor = System.Drawing.Color.LightPink ;
                                        this.flxIncentive.SetCellStyle(flxIncentive.Rows.Count - 1, k, "test");
                                    }
                                    else
                                    {
                                        C1.Win.C1FlexGrid.CellStyle cs1 = this.flxIncentive.Styles.Add("test1");
                                        cs1.BackColor = System.Drawing.Color.LightSkyBlue;
                                        this.flxIncentive.SetCellStyle(flxIncentive.Rows.Count - 1, k, "test1");
                                    }
                                    
                                }
                            }
                        }


                        //cs.Border.Style = C1.Win.C1FlexGrid.BorderStyleEnum.Flat;
                        //cs.Border.Direction = C1.Win.C1FlexGrid.BorderDirEnum.Both;
                        //cs.Border.Color = Color.Black;
                        //cs.Border.Width = 1;

                        //if (flxIncentive.Rows.Count > 3)
                        //{
                        //    if (Convert.ToString(flxIncentive[i + 1, 1]) == Convert.ToString(flxIncentive[i - 1, 1]))
                        //    {
                        //        cs.BackColor = System.Drawing.Color.LightGray;
                        //    }
                        //    else
                        //    {
                        //        cs.BackColor = System.Drawing.Color.Red;
                        //    }
                        //    for (int k = 6; k < flxIncentive.Cols.Count; k++)
                        //    {
                        //        this.flxIncentive.SetCellStyle(i + 1, k, "test");
                        //    }
                        //}

                        //if (DT1.Rows[i]["EmployeeCode"].ToString() == "2044")
                        //{
                        
                        //}


                    }
                    //}
                }
                else
                {
                    MessageBox.Show("No Records Found", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                flxIncentive.Cols[0].AllowMerging = true;
                flxIncentive.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                flxIncentive.Cols[1].AllowMerging = true;
                flxIncentive.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                flxIncentive.Cols[2].AllowMerging = true;
                flxIncentive.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                flxIncentive.Cols[3].AllowMerging = true;
                flxIncentive.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                flxIncentive.Cols[4].AllowMerging = true;
                flxIncentive.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                flxIncentive.Cols[5].AllowMerging = true;
                flxIncentive.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                flxIncentive.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                flxIncentive.AutoSizeCols();
                //flxIncentive.Tree.Sort(4, SortFlags.None, 0, 0);
                // SW.SWRowHeaderNocomp(flxIncentive);
                flxIncentive.AllowEditing = false;
                flxIncentive.AllowSorting = AllowSortingEnum.None;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
                Cursor.Current = Cursors.Default;
            }
        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            DTP.Text = Convert.ToString(DateTime.Now);
            txtIncentivename.Clear();
            flxIncentive.DataSource = null;
            flxIncentive.Rows.Count = 1;
       
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "IncentiveName":
                    SW.SWComSearch("select distinct  IncentiveName from I01_IncentiveUserUpload where Convert(date,PDate,103) =Convert(date,'" + DTP.Text + "',103)", "IncentiveName", "IncentiveName", "", this, "Where", "Incentive Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "IncentiveName":
                    txtIncentivename.Text = FrmView.listvar;
                    break;

            }

        }

        private void txtIncentivename_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("IncentiveName");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IncentiveRpt");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtIncentivename_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("IncentiveName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IncentiveRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtIncentivename_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("IncentiveName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "IncentiveRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtIncentivename_Enter(object sender, EventArgs e)
        {
            lblhelp.Visible = true;
        }

        private void txtIncentivename_LocationChanged(object sender, EventArgs e)
        {

        }

        private void txtIncentivename_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                flxIncentive.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = flxIncentive.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            flxIncentive.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

    }
}
