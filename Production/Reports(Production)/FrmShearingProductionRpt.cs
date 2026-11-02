using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmShearingProductionRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        
        DataTable dt = new DataTable();
       
        
         public FrmShearingProductionRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMatReqVsIssue_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }                
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
              
        private void FrmMatReqVsIssue_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatReqVsIssue_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Location":
                    SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "MainItem":
                        string str1 = "select distinct c.ItemCode,d.ItemName from ShearingProdEntryHd A,ShearingProdEntryDt1 c,Tbl_Location B,Tbl_ItemHd d where c.ItemCode=d.ItemCode and a.EntryNo=c.EntryNo and A.LocationCode = B.LocationCode  and a.AccYear='" + SW.AccountYear() + "' and a.EntryDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtEntryNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.EntryNo=" + "'" + TxtEntryNo.Text + "'";
                        }
                        if (TxtItemCode1.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.MaterialCode=" + "'" + TxtItemCode1.Text + "'";
                        }

                        SW.SWComSearch(str1, "MainItem", "c.ItemCode", "d.ItemName", this, "where", "Main Item Code", "Main Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "SubItem":
                        string str6 = "select distinct c.MaterialCode,d.ItemName from ShearingProdEntryHd A,ShearingProdEntryDt1 c,Tbl_Location B,Tbl_ItemHd d where c.MaterialCode=d.ItemCode and a.EntryNo=c.EntryNo and A.LocationCode = B.LocationCode  and a.AccYear='" + SW.AccountYear() + "' and a.EntryDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            str6 = str6 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtEntryNo.Text != "")
                        {
                            str6 = str6 + "and" + " " + "a.EntryNo=" + "'" + TxtEntryNo.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str6 = str6 + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }

                        SW.SWComSearch(str6, "SubItem", "c.MaterialCode", "d.ItemName", this, "where", "Sub Item Code", "Sub Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                case "EntryNo":
                        string str2 = "select distinct A.EntryNo,a.EntryDate from ShearingProdEntryHd A,ShearingProdEntryDt1 c,Tbl_Location B,Tbl_ItemHd d where c.ItemCode=d.ItemCode and a.EntryNo=c.EntryNo and A.LocationCode = B.LocationCode  and a.AccYear='" + SW.AccountYear() + "' and a.EntryDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }                       
                        if (TxtItemCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtItemCode1.Text != "")
                        {
                            str2 = str2 + "and" + " " + "c.MaterialCode=" + "'" + TxtItemCode1.Text + "'";
                        }                        

                        SW.SWComSearch(str2, "EntryNo", "A.EntryNo", "a.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;                
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;                                   
                case "EntryNo":
                    TxtEntryNo.Text = FrmView.listvar;                   
                    BtnProcess.Focus();
                    break;
                case "MainItem":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "SubItem":
                    TxtItemCode1.Text = FrmView.listvar;
                    TxtItemName1.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                LoadShearingProdution();
                SW.SWRowHeaderNocomp(FlexMatReqVsIssue);                          
            }
            else
            {
                MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);            
            dt.Rows.Clear();
            FlexMatReqVsIssue.DataSource = null;
            //FlexMatReqVsIssue.Rows = 1;
            FlexMatReqVsIssue.Rows.Count = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }            
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexMatReqVsIssue.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexMatReqVsIssue.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexMatReqVsIssue.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtMatReqno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                        Callsearch("MatRequest");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                        FrmV.Show(this);                    
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtMatReqno, LblHp4, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {                   
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MatRequest");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            TxtMatReqno.Clear();
                        }
                    }                
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {                                             
                            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                            {
                                Callsearch("MatRequest");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                                FrmV.Show(this);
                            }
                            e.Handled = true;                        
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtMatReqno.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }               

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void LoadShearingProdution()
        {
            try
            {
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                DataTable dtLoad = new DataTable();
                string date = "";
                dt = BL.SelectProductionEntrySummaryRpt(TxtLocationCode.Text, TxtEntryNo.Text, TxtItemCode.Text, TxtItemCode1.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcess");                
                FlexMatReqVsIssue.Cols.Count = 23;
                FlexMatReqVsIssue.Rows.Count = 1;
                if (dt.Rows.Count > 0)
                {
                 //   FlexMatReqVsIssue.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                   // FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexMatReqVsIssue.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //FlexMatReqVsIssue.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //FlexMatReqVsIssue.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                  //  FlexMatReqVsIssue.AllowMerging = AllowMergingEnum.RestrictCols;
                    FlexMatReqVsIssue.AllowDragging = AllowDraggingEnum.Columns;
                    FlexMatReqVsIssue.AllowFreezing = AllowFreezingEnum.Both;
                    FlexMatReqVsIssue.AutoSizeCols();
                    FlexMatReqVsIssue[0, 0] = "SL No";
                    FlexMatReqVsIssue[0, 1] = "Location Code";
                    FlexMatReqVsIssue[0, 2] = "Entry No";
                    FlexMatReqVsIssue[0, 3] = "Entry Date";
                    FlexMatReqVsIssue[0, 4] = "Issue No";
                    FlexMatReqVsIssue[0, 5] = "MGrnno";
                    FlexMatReqVsIssue[0, 6] = "Main Item Code";
                    FlexMatReqVsIssue[0, 7] = "Main Item Name";
                    FlexMatReqVsIssue[0, 8] = "Length";
                    FlexMatReqVsIssue[0, 9] = "Width";
                    FlexMatReqVsIssue[0, 10] = "Thickness";
                    FlexMatReqVsIssue[0, 11] = "Density";
                    FlexMatReqVsIssue[0, 12] = "SurfaceArea";
                    FlexMatReqVsIssue[0, 13] = "MGrnno";
                    FlexMatReqVsIssue[0, 14] = "Sub Item Code";
                    FlexMatReqVsIssue[0, 15] = "Sub Item Name";
                    FlexMatReqVsIssue[0, 16] = "Quantity";
                    FlexMatReqVsIssue[0, 17] = "Weight";
                    FlexMatReqVsIssue[0, 18] = "Total Weight";
                    FlexMatReqVsIssue[0, 19] = "Weight Diff";
                    FlexMatReqVsIssue[0, 20] = "Scrap Weight";
                    FlexMatReqVsIssue[0, 21] = "Scrap Per";
                    FlexMatReqVsIssue[0, 22] = "Type";



                    System.Globalization.CultureInfo language = new System.Globalization.CultureInfo("hi-IN");
                    InputLanguage.CurrentInputLanguage = InputLanguage.FromCulture(language);
                    // Set the Format of the respective Column to Currency
                    //FlexMatReqVsIssue.AllowDragging = AllowDraggingEnum.Columns;

                 
        
                    //*** Level One ***//
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        //FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;
                        //FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, true);
                        //FlexMatReqVsIssue.set_RowOutlineLevel(FlexMatReqVsIssue.Rows - 1, 0);
                        //FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 0] = dt.Rows[i]["LocationCode"].ToString();
                        //  FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 1] =SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        //  //FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] = dt.Rows[i]["issueQty"].ToString();
                        //FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 9] = Convert.ToDouble(dt.Rows[i]["WIPQty"]).ToString("F2");

                     
                        //FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, true);
                        //FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, Color.LightCoral);
                        //FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, Color.Black);
                        if (dt.Rows.Count > 0)
                        {
                            if (Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                            {
                                date = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            }
                            FlexMatReqVsIssue.Rows.Count = FlexMatReqVsIssue.Rows.Count + 1;
                            //FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, true);
                            //FlexMatReqVsIssue.set_RowOutlineLevel(FlexMatReqVsIssue.Rows - 1, 0);
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 2] = dt.Rows[i]["EntryNo"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 3] = date;
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 4] = dt.Rows[i]["IssueNo"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 5] = dt.Rows[i]["MGrnno"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 7] = dt.Rows[i]["ItemName"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 8] = dt.Rows[i]["PLength"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 9] = dt.Rows[i]["Width"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 10] = dt.Rows[i]["Thickness"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 11] = dt.Rows[i]["Density"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 12] = dt.Rows[i]["SurfaceArea"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 13] = dt.Rows[i]["MGrnno"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 14] = dt.Rows[i]["MaterialCode"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 15] = dt.Rows[i]["SubItemName"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 16] = dt.Rows[i]["Qty"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 17] = dt.Rows[i]["Weight"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 18] = dt.Rows[i]["pWeight"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 19] = dt.Rows[i]["Diff"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 20] = dt.Rows[i]["ScrapWeight"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 21] = dt.Rows[i]["Scrapper"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows.Count - 1, 22] = dt.Rows[i]["StockType"].ToString();
                        }
                    }
                    FlexMatReqVsIssue.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    FlexMatReqVsIssue.Cols[1].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[2].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[3].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[4].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[5].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[6].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[7].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[8].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[9].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[10].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[11].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[12].AllowMerging = true;

                    FlexMatReqVsIssue.Cols[13].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[14].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[15].AllowMerging = true;
                   // FlexMatReqVsIssue.Cols[16].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[17].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[18].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[19].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[12].AllowMerging = true;
                    FlexMatReqVsIssue.Cols[13].AllowMerging = true;
          
         
                    FlexMatReqVsIssue.AutoSizeCols();
                    j++;
                }                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtMainGrpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtMainGrpCode, label1, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("MainGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                            FrmV.Show(this);
                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtMainGrpCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtMainGrpCode.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label1.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSubGrpCode, label3, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtSubGrpCode.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("SubGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                            FrmV.Show(this);
                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtSubGrpCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label3.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtEntryNo, label4, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtEntryNo.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                            FrmV.Show(this);
                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtEntryNo.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                label4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("MainItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtItemName, label2,0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MainItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtItemCode.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("MainItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                            FrmV.Show(this);
                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtItemCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("SubItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode1_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtItemName1, label5, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtItemCode.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("SubItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProductionEntryRpt");
                            FrmV.Show(this);
                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtItemCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode1_Leave(object sender, EventArgs e)
        {
            try
            {
                label5.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }                            
    }
}
