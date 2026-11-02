using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmMaintenanceScheduleConfirmationReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult, TmpInc;
        int IntIncNo;
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        DataTable DtDatas = new DataTable();
        DataTable DtDatas1 = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        public FrmMaintenanceScheduleConfirmationReport()
        {
            InitializeComponent();
        }
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSalesSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                   
                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_MainTypedt", "ItemCode", FrmView.listvar);
                        break;


                    case "MainCode":
                        TxtMainCode.Text = FrmView.listvar;
                        TxtMainName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                  
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ItemCode":

                        string str = "select distinct a.ItemCode from (select distinct a.LocationCode,a.MainCode,C.MainName,a.ItemCode,a.SchEntryNo,a.SchMonth,a.SchYear,a.SchType,A.EntryNo from Tbl_MainScheduleConfHd a,Tbl_MainType C where a.MainCode=c.MainCode )a left join Tbl_MainScheduleConfDt b on a.EntryNo=b.EntryNo where a.SchType= '" + CmbType.Text + "' ";
 
                            if (TxtMainCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.MainCode=" + "'" + TxtMainCode.Text + "'";
                            }
                            if (TxtLocationCode.Text != "")
                            {
                                str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }

                            SW.SWComSearch(str, "ItemCode", "a.ItemCode", "", this, "where", "Item Code", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                    case "MainCode":

                             string str1 = "select distinct a.MainCode,a.MainName from (select distinct a.LocationCode,a.MainCode,C.MainName,a.ItemCode,a.SchEntryNo,a.SchMonth,a.SchYear,a.SchType,A.EntryNo from Tbl_MainScheduleConfHd a,Tbl_MainType C where a.MainCode=c.MainCode )a left join Tbl_MainScheduleConfDt b on a.EntryNo=b.EntryNo where a.SchType= '" + CmbType.Text + "' ";

                                if (TxtItemCode.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtLocationCode.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                SW.SWComSearch(str1, "MainCode", "a.MainCode", "a.MainName", this, "where", "Main Code", "Main Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            
                            break;

                    case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,b.LocationName from Tbl_MainScheduleConfHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SchType = '" + CmbType.Text + "' ", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

       
       
        public void LoadReport()
        {

            GrdSalesSummary.Rows.Count = 1;
            GrdSalesSummary.Cols.Count = 56;
            GrdSalesSummary[0, 0] = "SL.NO";
            GrdSalesSummary[0, 1] = "Location Code";
            GrdSalesSummary[0, 2] = "Main Code";
            GrdSalesSummary[0, 3] = "Main Name";
            GrdSalesSummary[0, 4] = "Item Code";
            GrdSalesSummary[0, 5] = "Item Name";
            GrdSalesSummary[0, 6] = "Schedule EntryNo";
            GrdSalesSummary[0, 7] = "Schedule Month";
            GrdSalesSummary[0, 8] = "Schedule Year";
            GrdSalesSummary[0, 9] = "Schedule Type";
            GrdSalesSummary[0, 10] = "Entry No";
            
            GrdSalesSummary[0, 11] = "CheckList";
            GrdSalesSummary[0, 12] = "Date1";
            GrdSalesSummary[0, 13] = "Date2";
            GrdSalesSummary[0, 14] = "Date3";
            GrdSalesSummary[0, 15] = "Date4";
            GrdSalesSummary[0, 16] = "Date5";
            GrdSalesSummary[0, 17] = "Date6";
            GrdSalesSummary[0, 18] = "Date7";
            GrdSalesSummary[0, 19] = "Date8";
            GrdSalesSummary[0, 20] = "Date9";
            GrdSalesSummary[0, 21] = "Date10";
            GrdSalesSummary[0, 22] = "Date11";
            GrdSalesSummary[0, 23] = "Date12";
            GrdSalesSummary[0, 24] = "Date13";
            GrdSalesSummary[0, 25] = "Date14";
            GrdSalesSummary[0, 26] = "Date15";
            GrdSalesSummary[0, 27] = "Date16";
            GrdSalesSummary[0, 28] = "Date17";
            GrdSalesSummary[0, 29] = "Date18";
            GrdSalesSummary[0, 30] = "Date19";
            GrdSalesSummary[0, 31] = "Date20";
            GrdSalesSummary[0, 32] = "Date21";
            GrdSalesSummary[0, 33] = "Date22";
            GrdSalesSummary[0, 34] = "Date23";
            GrdSalesSummary[0, 35] = "Date24";
            GrdSalesSummary[0, 36] = "Date25";
            GrdSalesSummary[0, 37] = "Date26";
            GrdSalesSummary[0, 38] = "Date27";
            GrdSalesSummary[0, 39] = "Date28";
            GrdSalesSummary[0, 40] = "Date29";
            GrdSalesSummary[0, 41] = "Date30";
            GrdSalesSummary[0, 42] = "Date31";
            GrdSalesSummary[0, 43] = "JAN";
            GrdSalesSummary[0, 44] = "FEB";
            GrdSalesSummary[0, 45] = "MAR";
            GrdSalesSummary[0, 46] = "APR";
            GrdSalesSummary[0, 47] = "MAY";
            GrdSalesSummary[0, 48] = "JUN";
            GrdSalesSummary[0, 49] = "JUL";
            GrdSalesSummary[0, 50] = "AUG";
            GrdSalesSummary[0, 51] = "SEP";
            GrdSalesSummary[0, 52] = "OCT";
            GrdSalesSummary[0, 53] = "NOV";
            GrdSalesSummary[0, 54] = "DEC";
            GrdSalesSummary[0, 55] = "YEAR";

            if (CmbType.Text == "Monthly")
            {
                for (int i = 11; i <= 42; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = false;
                    GrdSalesSummary.Cols[55].Visible = false;
                }
                for (int i = 42; i <= 53; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = true;
                }
            }

            if (CmbType.Text == "Daily")
            {
                for (int i = 42; i <= 53; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = false;
                    GrdSalesSummary.Cols[55].Visible = false;
                }
                for (int i = 11; i <= 41; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = true;
                }
            }
            if (CmbType.Text == "Yearly")
            {
                for (int i = 11; i <= 53; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = false;
                }
                GrdSalesSummary.Cols[55].Visible = true;
               
            }
            if (CmbType.Text == "Weekly")
            {
                for (int i = 11; i <= 41; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = false;
                    GrdSalesSummary.Cols[55].Visible = false;
                }
                for (int i = 47; i <= 54; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = false;
                }
                for (int i = 42; i <= 47; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = true;
                    GrdSalesSummary[0, 43] = "1st Week";
                    GrdSalesSummary[0, 44] = "2nd Week";
                    GrdSalesSummary[0, 45] = "3rd Week";
                    GrdSalesSummary[0, 46] = "4th Week";
                    GrdSalesSummary[0, 47] = "5th Week";
                }
                GrdSalesSummary.Cols[48].Visible = false;
            }
            if (CmbType.Text == "Quarterly")
            {
                for (int i = 11; i <= 41; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = false;
                    GrdSalesSummary.Cols[55].Visible = false;
                }
                for (int i = 46; i <= 54; i++)
                {
                    GrdSalesSummary.Cols[i + 1].Visible = false;
                }
                for (int i = 42; i <= 46; i++)
                {
                    GrdSalesSummary[0, 43] = "Jan-Mar";
                    GrdSalesSummary[0, 44] = "Apr-Jun";
                    GrdSalesSummary[0, 45] = "Jul-Sep";
                    GrdSalesSummary[0, 46] = "Oct-Dec";

                }
            }
                if (CmbType.Text == "Halferly")
                {
                    for (int i = 11; i <= 41; i++)
                    {
                        GrdSalesSummary.Cols[i + 1].Visible = false;
                        GrdSalesSummary.Cols[55].Visible = false;
                    }
                    for (int i = 44; i <= 54; i++)
                    {
                        GrdSalesSummary.Cols[i + 1].Visible = false;
                    }
                    for (int i = 42; i <= 44; i++)
                    {
                        GrdSalesSummary[0, 43] = "Apr-Sep";
                        GrdSalesSummary[0, 44] = "Oct-Mar";

                    }
                }


                CellStyle cs = GrdSalesSummary.Styles.Add("First");
                cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                GrdSalesSummary.Rows[0].Style = cs;
                GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                DtDatas = BL.MaintenanceScheduleSummaryReport(TxtLocationCode.Text, TxtMainCode.Text, "", "", "", TxtItemCode.Text, "BtnProcess", CmbType.Text);

                if (DtDatas.Rows.Count > 0)
                {
                    if (CmbType.Text == "Monthly")
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["MainCode"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["MainName"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdSalesSummary[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", DtDatas.Rows[i]["ItemCode"].ToString());
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["SchEntryNo"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["SchYear"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["SchType"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["EntryNo"].ToString();
                            string a =  DtDatas.Rows[i]["CheckCode"].ToString();
                            GrdSalesSummary[i + 1, 11] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DtDatas.Rows[i]["CheckCode"].ToString());

                            if (DtDatas.Rows[i]["Date1"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 43] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 43] = "";
                            }
                            if (DtDatas.Rows[i]["Date2"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 44] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 44] = "";
                            }
                            if (DtDatas.Rows[i]["Date3"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 45] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 45] = "";
                            }
                            if (DtDatas.Rows[i]["Date4"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 46] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 46] = "";
                            }
                            if (DtDatas.Rows[i]["Date5"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 47] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 47] = "";
                            }
                            if (DtDatas.Rows[i]["Date6"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 48] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 48] = "";
                            }
                            if (DtDatas.Rows[i]["Date7"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 49] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 49] = "";
                            }
                            if (DtDatas.Rows[i]["Date8"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 50] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 50] = "";
                            }
                            if (DtDatas.Rows[i]["Date9"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 51] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 51] = "";
                            }
                            if (DtDatas.Rows[i]["Date10"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 52] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 52] = "";
                            }
                            if (DtDatas.Rows[i]["Date11"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 53] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 53] = "";
                            }
                            if (DtDatas.Rows[i]["Date12"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 54] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 54] = "";
                            }
                            //GrdSalesSummary.AllowMerging = AllowMergingEnum.Default;
                            //GrdSalesSummary.AllowMerging = AllowMergingEnum.Free;




                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();

                    }

                    if (CmbType.Text == "Weekly")
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["MainCode"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["MainName"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdSalesSummary[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", DtDatas.Rows[i]["ItemCode"].ToString());
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["SchEntryNo"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["SchYear"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["SchType"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["EntryNo"].ToString();
                            string a = DtDatas.Rows[i]["CheckCode"].ToString();
                            GrdSalesSummary[i + 1, 11] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DtDatas.Rows[i]["CheckCode"].ToString());

                            if (DtDatas.Rows[i]["Date1"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 43] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 43] = "";
                            }
                            if (DtDatas.Rows[i]["Date2"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 44] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 44] = "";
                            }
                            if (DtDatas.Rows[i]["Date3"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 45] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 45] = "";
                            }
                            if (DtDatas.Rows[i]["Date4"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 46] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 46] = "";
                            }
                            if (DtDatas.Rows[i]["Date5"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 47] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 47] = "";
                            }

                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }

                    if (CmbType.Text == "Quarterly")
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["MainCode"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["MainName"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdSalesSummary[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", DtDatas.Rows[i]["ItemCode"].ToString());
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["SchEntryNo"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["SchYear"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["SchType"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["EntryNo"].ToString();
                            string a = DtDatas.Rows[i]["CheckCode"].ToString();
                            GrdSalesSummary[i + 1, 11] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DtDatas.Rows[i]["CheckCode"].ToString());

                            if (DtDatas.Rows[i]["Date1"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 43] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 43] = "";
                            }
                            if (DtDatas.Rows[i]["Date2"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 44] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 44] = "";
                            }
                            if (DtDatas.Rows[i]["Date3"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 45] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 45] = "";
                            }
                            if (DtDatas.Rows[i]["Date4"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 46] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 46] = "";
                            }

                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }

                    if (CmbType.Text == "Halferly")
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["MainCode"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["MainName"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdSalesSummary[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", DtDatas.Rows[i]["ItemCode"].ToString());
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["SchEntryNo"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["SchYear"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["SchType"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["EntryNo"].ToString();
                            string a = DtDatas.Rows[i]["CheckCode"].ToString();
                            GrdSalesSummary[i + 1, 11] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DtDatas.Rows[i]["CheckCode"].ToString());

                            if (DtDatas.Rows[i]["Date1"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 43] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 43] = "";
                            }
                            if (DtDatas.Rows[i]["Date2"].ToString() != "")
                            {
                                GrdSalesSummary[i + 1, 44] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 44] = "";
                            }
                        }

                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }


                    if (CmbType.Text == "Daily")
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["MainCode"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["MainName"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdSalesSummary[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", DtDatas.Rows[i]["ItemCode"].ToString());
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["SchEntryNo"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["SchYear"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["SchType"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["EntryNo"].ToString();
                            string a = DtDatas.Rows[i]["CheckCode"].ToString();
                            GrdSalesSummary[i + 1, 11] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DtDatas.Rows[i]["CheckCode"].ToString());

                            if (DtDatas.Rows[i]["Date1"].ToString() != "" && DtDatas.Rows[i]["Date1"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 12] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 12] = "";
                            }
                            if (DtDatas.Rows[i]["Date2"].ToString() != "" && DtDatas.Rows[i]["Date2"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 13] = "OK";
                            }
                            else
                            {

                                GrdSalesSummary[i + 1, 13] = "";
                            }
                            if (DtDatas.Rows[i]["Date3"].ToString() != "" && DtDatas.Rows[i]["Date3"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 14] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 14] = "";
                            }
                            if (DtDatas.Rows[i]["Date4"].ToString() != "" && DtDatas.Rows[i]["Date4"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 15] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 15] = "";
                            }
                            if (DtDatas.Rows[i]["Date5"].ToString() != "" && DtDatas.Rows[i]["Date5"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 16] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 16] = "";
                            }
                            if (DtDatas.Rows[i]["Date6"].ToString() != "" && DtDatas.Rows[i]["Date6"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 17] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 17] = "";
                            }
                            if (DtDatas.Rows[i]["Date7"].ToString() != "" && DtDatas.Rows[i]["Date7"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 18] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 18] = "";
                            }
                            if (DtDatas.Rows[i]["Date8"].ToString() != "" && DtDatas.Rows[i]["Date8"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 19] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 19] = "";
                            }
                            if (DtDatas.Rows[i]["Date9"].ToString() != "" && DtDatas.Rows[i]["Date9"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 20] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 20] = "";
                            }
                            if (DtDatas.Rows[i]["Date10"].ToString() != "" && DtDatas.Rows[i]["Date10"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 21] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 21] = "";
                            }
                            if (DtDatas.Rows[i]["Date11"].ToString() != "" && DtDatas.Rows[i]["Date11"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 22] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 22] = "";
                            }
                            if (DtDatas.Rows[i]["Date12"].ToString() != "" && DtDatas.Rows[i]["Date12"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 23] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 23] = "";
                            }
                            if (DtDatas.Rows[i]["Date13"].ToString() != "" && DtDatas.Rows[i]["Date13"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 24] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 24] = "";
                            }
                            if (DtDatas.Rows[i]["Date14"].ToString() != "" && DtDatas.Rows[i]["Date14"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 25] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 25] = "";
                            }
                            if (DtDatas.Rows[i]["Date15"].ToString() != "" && DtDatas.Rows[i]["Date15"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 26] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 26] = "";
                            }
                            if (DtDatas.Rows[i]["Date16"].ToString() != "" && DtDatas.Rows[i]["Date16"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 27] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 27] = "";
                            }
                            if (DtDatas.Rows[i]["Date17"].ToString() != "" && DtDatas.Rows[i]["Date17"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 28] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 28] = "";
                            }
                            if (DtDatas.Rows[i]["Date18"].ToString() != "" && DtDatas.Rows[i]["Date18"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 29] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 29] = "";
                            }
                            if (DtDatas.Rows[i]["Date19"].ToString() != "" && DtDatas.Rows[i]["Date19"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 30] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 30] = "";
                            }
                            if (DtDatas.Rows[i]["Date20"].ToString() != "" && DtDatas.Rows[i]["Date20"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 31] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 31] = "";
                            }
                            if (DtDatas.Rows[i]["Date21"].ToString() != "" && DtDatas.Rows[i]["Date21"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 32] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 32] = "";
                            }
                            if (DtDatas.Rows[i]["Date22"].ToString() != "" && DtDatas.Rows[i]["Date22"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 33] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 33] = "";
                            }
                            if (DtDatas.Rows[i]["Date23"].ToString() != "" && DtDatas.Rows[i]["Date23"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 34] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 34] = "";
                            }
                            if (DtDatas.Rows[i]["Date24"].ToString() != "" && DtDatas.Rows[i]["Date24"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 35] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 35] = "";
                            }
                            if (DtDatas.Rows[i]["Date25"].ToString() != "" && DtDatas.Rows[i]["Date25"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 36] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 36] = "";
                            }
                            if (DtDatas.Rows[i]["Date26"].ToString() != "" && DtDatas.Rows[i]["Date26"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 37] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 37] = "";
                            }
                            if (DtDatas.Rows[i]["Date27"].ToString() != "" && DtDatas.Rows[i]["Date27"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 38] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 38] = "";
                            }
                            if (DtDatas.Rows[i]["Date28"].ToString() != "" && DtDatas.Rows[i]["Date28"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 39] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 39] = "";
                            }
                            if (DtDatas.Rows[i]["Date29"].ToString() != "" && DtDatas.Rows[i]["Date29"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 40] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 40] = "";
                            }
                            if (DtDatas.Rows[i]["Date30"].ToString() != "" && DtDatas.Rows[i]["Date30"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 41] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 41] = "";
                            }
                            if (DtDatas.Rows[i]["Date31"].ToString() != "" && DtDatas.Rows[i]["Date31"].ToString() != "0")
                            {
                                GrdSalesSummary[i + 1, 42] = "OK";
                            }
                            else
                            {
                                GrdSalesSummary[i + 1, 42] = "";
                            }

                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                    if (CmbType.Text == "Yearly")
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["MainCode"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["MainName"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdSalesSummary[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", DtDatas.Rows[i]["ItemCode"].ToString());
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["SchEntryNo"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["SchYear"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["SchType"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["EntryNo"].ToString();
                            string a = DtDatas.Rows[i]["CheckCode"].ToString();
                            GrdSalesSummary[i + 1, 11] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DtDatas.Rows[i]["CheckCode"].ToString());

                            string year = DtDatas.Rows[i]["SchYear"].ToString();
                            string year1 = year.Substring(0, 4);
                            GrdSalesSummary[i + 1, 55] = "OK" + " " + "[" + year1 + "]";
                            GrdSalesSummary.AllowMerging = AllowMergingEnum.RestrictCols;

                        }

                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }

                    GrdSalesSummary.Cols[1].AllowMerging = true;
                    GrdSalesSummary.Cols[2].AllowMerging = true;
                    GrdSalesSummary.Cols[3].AllowMerging = true;
                    GrdSalesSummary.Cols[4].AllowMerging = true;
                    GrdSalesSummary.Cols[5].AllowMerging = true;
                    GrdSalesSummary.Cols[6].AllowMerging = true;
                    GrdSalesSummary.Cols[7].AllowMerging = true;
                    GrdSalesSummary.Cols[8].AllowMerging = true;
                    GrdSalesSummary.Cols[9].AllowMerging = true;
                    GrdSalesSummary.Cols[10].AllowMerging = true;

                }
            

      
        }
                
           
        private void TxLocationCode_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxLocationCode_Leave(object sender, EventArgs e)
        {
           
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                LoadReport();
            }
            else
            {
                MessageBox.Show("Please Select Type");
                return;
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtMainCode.Clear();
            TxtMainName.Clear();
            GrdSalesSummary.Rows.Count = 1;
            CmbType.SelectedIndex = -1;
        }

        

        private void TxtMainGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MainCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }

                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtMainGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("MainCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtMainGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MainCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtMainGroupCode_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
        }

        private void TxtMainGroupCode_Leave(object sender, EventArgs e)
        {
            label12.Visible = false;
        }


        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }

                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtItemCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtItemCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }

                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void TxtItemCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaintenanceScheduleConfirmationReport");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Choose Type");
                    return;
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

        private void FrmMaintenanceScheduleConfirmationReport_FormClosing_1(object sender, FormClosingEventArgs e)
        {

            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (CmbType.Text != "")
            //{
            //    for (int i = 10; i <= 53; i++)
            //    {
            //        GrdSalesSummary.Cols[i + 1].Visible = false;
            //    }
            //}
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtMainCode.Clear();
            TxtMainName.Clear();
            GrdSalesSummary.Rows.Count = 1;
           
        }

        private void FrmMaintenanceScheduleConfirmationReport_Load(object sender, EventArgs e)
        {

        }


    }
}