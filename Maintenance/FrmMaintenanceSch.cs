using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmMaintenanceSch : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DataTable dt1 = new DataTable();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        public static string SelEntNo = "";
        String StrAction, ErrorResult;    
        private string MaintenCategory = "";
        int _intInc_No, _intInc_No1;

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
        public FrmMaintenanceSch()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MainSchedule":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "MACMAINSCH", "MainSchedule", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Item":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "ITEMSELECT", "Item", MaintenCategory, TxtMainType.Text, TxtLocCode.Text, "", "", "", "", "", "");
                        break;
                    case "MaintenanceType":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "MainType", "MaintenanceType", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "BDMAINLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "MainSchedule":
                        TxtSEntry.Text = FrmViewNew.listvar;
                        break;
                    case "Item":
                        FlxMainSchedule.Rows.Count = 1;
                        //TxtMachiNo.Text = FrmViewNew.listvar;
                        //TxtMachiName.Text = FrmViewNew.ListSubVar;
                        TxtSchedule.Text = FrmViewNew.ListSubVar1;
                        txtyear.Text = txtAccYear.Text;
                        TxtDummyNo.Text = FrmViewNew.ListSubVar2;
                        if (TxtSchedule.Text == "Monthly" || TxtSchedule.Text == "Quarterly" || TxtSchedule.Text == "Halferly" || TxtSchedule.Text == "Yearly")
                        {
                            cbomonth.Enabled = true;
                            lblMonth.Visible = false;
                            cbomonth.Visible = false;
                            lbls3.Visible = false;
                            txtyear.Focus();
                            CodeGen();
                        }
                        else
                        {
                            cbomonth.Enabled = true;
                            lblMonth.Visible = true;
                            cbomonth.Visible = true;
                            lbls3.Visible = true;
                            cbomonth.SelectedIndex = 10;
                            cbomonth.SelectedIndex = 0;
                            cbomonth.Focus();

                        }
                        
                        break;
                    case "MaintenanceType":
                        MaintenCategory = FrmViewNew.listvar;
                        TxtMainCategory.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);
                        TxtMainType.Text = FrmViewNew.ListSubVar1;
                        TxtMachiNo.Clear();
                        TxtMachiName.Clear();
                        TxtSchedule.Clear();
                        FlxMainSchedule.Rows.Count = 1;
                        //TxtMachiNo.Text = FrmViewNew.listvar;
                        //TxtMachiName.Text = FrmViewNew.ListSubVar;
                        TxtSchedule.Text = FrmViewNew.ListSubVar2;
                        txtyear.Text = txtAccYear.Text;
                        //TxtDummyNo.Text = FrmViewNew.ListSubVar2;
                        if (TxtSchedule.Text == "Monthly" || TxtSchedule.Text == "Quarterly" || TxtSchedule.Text == "Halferly" || TxtSchedule.Text == "Yearly")
                        {
                            cbomonth.Enabled = true;
                            lblMonth.Visible = false;
                            cbomonth.Visible = false;
                            lbls3.Visible = false;
                            txtyear.Focus();
                            CodeGen();
                        }
                        else
                        {
                            cbomonth.Enabled = true;
                            lblMonth.Visible = true;
                            cbomonth.Visible = true;
                            lbls3.Visible = true;
                            cbomonth.SelectedIndex = 10;
                            cbomonth.SelectedIndex = 0;
                            cbomonth.Focus();

                        }
                        break;
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid(string Event)
        {

            SFlxGrdMainSch.Rows.Count = 1;
            DataTable dt = new DataTable();

            if (Event == "Show")
            {
                dt = BL.MachMainselect("Show", "", "", "", "", "", "", "", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.MachMainselect("Fill", "", "", "", "", "", "", "", "", "");
            }
            FillData(dt);
        }

        private void FillData(DataTable dt)
        {
            SFlxGrdMainSch.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    SFlxGrdMainSch.Rows.Add();
                    SFlxGrdMainSch[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    //SFlxGrdMainSch[i + 1, 1] = dt.Rows[i]["MainCode"].ToString();
                    SFlxGrdMainSch[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                    SFlxGrdMainSch[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
                    SFlxGrdMainSch[i + 1, 3] = dt.Rows[i]["EntryNo"].ToString();
                    SFlxGrdMainSch[i + 1, 4] = dt.Rows[i]["ItemCode"].ToString();
                    SFlxGrdMainSch[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    SFlxGrdMainSch[i + 1, 8] = dt.Rows[i]["MainCode"].ToString();
                }
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intInc_No = SW.SWGetMaxCode("Tbl_MachMainScheduleHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                txtEntryNo.Text = "S" + Convert.ToString(String.Format("{0:D4}", _intInc_No));
                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear());
            }
        }

        private void FrmMaintenanceSch_Load(object sender, EventArgs e)
        {

        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtMainCategory_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if ((TxtLocCode.Text != ""))
                {
                    //if (StrAction == "Save")
                    //{
                    Callsearch("MaintenanceType");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                    FrmV.ShowDialog(this);
                    //}
                }

                else
                {
                    MessageBox.Show("Please Select The Location", SW.strCompanyName);
                }
            }
        }

        private void TxtMainCategory_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp1.Visible = true;
            }
        }

        private void TxtMainCategory_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp1.Visible = false;
            }
        }

        private void TxtMainCategory_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocCode.Text != "")
                    {
                        //if (StrAction == "Save")
                        //{
                        Callsearch("MaintenanceType");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                        FrmV.ShowDialog(this);
                        //}
                    }

                    else
                    {
                        MessageBox.Show("Please Select The Location", SW.strCompanyName);
                    }

                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtMainCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtLocCode.Text != "")
                {
                    //if (StrAction == "Save")
                    {
                        Callsearch("MaintenanceType");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                        FrmV.ShowDialog(this);
                    }
                }

                else
                {
                    MessageBox.Show("Please Select The Location", SW.strCompanyName);
                }
            }
            e.Handled = true;
        }

        private void TxtMachiNo_DoubleClick(object sender, EventArgs e)
        {
           
        }

        private void TxtMachiNo_Enter(object sender, EventArgs e)
        {
        }

        private void TxtMachiNo_Leave(object sender, EventArgs e)
        {
        }

        private void TxtMachiNo_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtMachiNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtMainCategory_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlxMainSchedule.Clear();
            if (TxtSchedule.Text == "Daily")
            {
                if (cbomonth.SelectedIndex == -1)
                {
                    MessageBox.Show("Select the Month");
                    return;
                }
           FlxMainSchedule.Rows.Count = 2;
            FlxMainSchedule.Rows.Fixed = 2;
            FlxMainSchedule.Cols.Count = 2;
            //FlxMainSchedule[0, 1] = "Date";
            //FlxMainSchedule[0, 0] = "Day";
            FlxMainSchedule[0, 1] = "Machine Name";
            FlxMainSchedule[0, 0] = "Machine Code";
            FlxMainSchedule[1, 1] = "Machine Name";
            FlxMainSchedule[1, 0] = "Machine Code";
            FlxMainSchedule.AllowMerging = AllowMergingEnum.RestrictCols;
            FlxMainSchedule.Cols[0].AllowMerging = true;
            FlxMainSchedule.Cols[1].AllowMerging = true;

            //FlxMainSchedule[0, 2] = " Select ";
            int year = int.Parse(txtyear.Text);
        string month = cbomonth.SelectedItem.ToString();
        DateTime dt = DateTime.ParseExact(month, "MMM", CultureInfo.InvariantCulture);
        int month1 = dt.Month;
        int DayCount = System.DateTime.DaysInMonth(year, month1);
        DataSet ds1 = new DataSet();
        string Code = SW.SWGet_Name("MainCode", "Tbl_MainType", "MainName", TxtMainCategory.Text);
        ds1 = BL.MachMainselectDs("ItemCode", "", "", "", "", "", Code, TxtMainType.Text);
            
            for (int i = 1; i <= DayCount; i++)
            {
                FlxMainSchedule.Cols.Add();
                FlxMainSchedule[0, FlxMainSchedule.Cols.Count-1] = i + "/" + month1 + "/" + year;
                string day = Convert.ToDateTime(FlxMainSchedule[0, FlxMainSchedule.Cols.Count - 1]).DayOfWeek.ToString();
                FlxMainSchedule[1, FlxMainSchedule.Cols.Count - 1] = day;
            }
            if (ds1.Tables[0].Rows.Count > 0)
            {
                for (int j = 0; j < ds1.Tables[0].Rows.Count; j++)
                {
                    FlxMainSchedule.Rows.Add();
                    FlxMainSchedule[j + 2, 0] = ds1.Tables[0].Rows[j]["ItemCode"].ToString();
                    FlxMainSchedule[j + 2, 1] = ds1.Tables[0].Rows[j]["ItemName"].ToString();
                }
            }
            for (int k = 2; k < FlxMainSchedule.Cols.Count; k++)
            {
                FlxMainSchedule.Cols[k].DataType = typeof(Boolean);
            }
            //C1.Win.C1FlexGrid.Column Col1 = FlxMainSchedule.Cols.Add();
            //Col1.DataType = typeof(Boolean);
            //Col1.Caption = "Select";
        }
            if (TxtSchedule.Text == "Monthly")
            {
               
                //FlxMainSchedule[0, 2] = " Select ";
                DataSet ds = new DataSet();
                ds = BL.MachMainselectDs("MonthlyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text, MaintenCategory, TxtMainType.Text);
                int Count = 0;
                String MonthlyCount = "";
                MonthlyCount = ds.Tables[0].Rows[0]["MonthlyCount"].ToString();
                Count = Convert.ToInt32(MonthlyCount);
                if (Count > 0)
                {
                    MessageBox.Show("This Month already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                }
                else
                {

                    FlxMainSchedule.Rows.Count = 1;
                    FlxMainSchedule.Rows.Fixed = 1;
                    FlxMainSchedule.Cols.Count = 1;
                    FlxMainSchedule.Rows.Count = 13;
                    FlxMainSchedule[0, 0] = "Month";
                   // FlxMainSchedule[0, 1] = "Select";
                    FlxMainSchedule[1, 0] = "Jan";
                    FlxMainSchedule[2, 0] = "Feb";
                    FlxMainSchedule[3, 0] = "Mar";
                    FlxMainSchedule[4, 0] = "Apr";
                    FlxMainSchedule[5, 0] = "May";
                    FlxMainSchedule[6, 0] = "Jun";
                    FlxMainSchedule[7, 0] = "Jul";
                    FlxMainSchedule[8, 0] = "Aug";
                    FlxMainSchedule[9, 0] = "Sep";
                    FlxMainSchedule[10, 0] = "Oct";
                    FlxMainSchedule[11, 0] = "Nov";
                    FlxMainSchedule[12, 0] = "Dec";
                        C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                        colum.DataType = typeof(DateTime);
                        colum.Caption = "Select Date";
                }

            }
            if (TxtSchedule.Text == "Weekly")
            {
                DataSet ds = new DataSet();
                ds = BL.MachMainselectDs("WeeklyCount", "", TxtMachiNo.Text, TxtSchedule.Text,cbomonth.Text, txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                int Count = 0;
                String MonthlyCount = "";
                MonthlyCount = ds.Tables[0].Rows[0]["WeeklyCount"].ToString();
                Count = Convert.ToInt32(MonthlyCount);
                if (Count > 0)
                {
                    MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                }
                else
                {
                    if (cbomonth.SelectedIndex == -1)
                    {
                        MessageBox.Show("Select the Month");
                        return;
                    }
                    FlxMainSchedule.Rows.Count = 1;
                    FlxMainSchedule.Rows.Fixed = 1;
                    FlxMainSchedule.Cols.Count = 1;
                    FlxMainSchedule[0, 0] = "Weeks";
                    DateTime today = new DateTime();
                    today = Convert.ToDateTime(1 + "/" + cbomonth.SelectedItem.ToString() + "/" + txtyear.Text);
                    int daysInMonth = DateTime.DaysInMonth(today.Year, today.Month);
                    DateTime firstOfMonth = new DateTime(today.Year, today.Month, 1);
                    int firstDayOfMonth = (int)firstOfMonth.DayOfWeek;
                    int weeksInMonth = (int)Math.Ceiling((firstDayOfMonth + daysInMonth) / 7.0);
                    for (int i = 1; i <= weeksInMonth; i++)
                    {
                        FlxMainSchedule.Rows.Add();
                        FlxMainSchedule[i, 0] = " Week " + i;
                    }
                    C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                    colum.DataType = typeof(DateTime);
                    colum.Caption = "Select Date";
                }
            }
            if (TxtSchedule.Text == "Quarterly")
            {
                DataSet ds = new DataSet();
                ds = BL.MachMainselectDs("QuartelyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                int Count = 0;
                String MonthlyCount = "";
                MonthlyCount = ds.Tables[0].Rows[0]["QuartelyCount"].ToString();
                Count = Convert.ToInt32(MonthlyCount);
                if (Count > 0)
                {
                    MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                }
                else
                {
                   
                    FlxMainSchedule.Rows.Count = 1;
                    FlxMainSchedule.Rows.Fixed = 1;
                    FlxMainSchedule.Cols.Count = 1;
                    FlxMainSchedule.Rows.Count = 5;
                    FlxMainSchedule[0, 0] = "Quarterly";
                    FlxMainSchedule[4, 0] = "Jan-Mar";
                    FlxMainSchedule[1, 0] = "Apr-Jun";
                    FlxMainSchedule[2, 0] = "Jul-Sep";
                    FlxMainSchedule[3, 0] = "Oct-Dec";
                    C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                    colum.DataType = typeof(DateTime);
                    colum.Caption = "Select Date";                   
                            
                }
            }
            if (TxtSchedule.Text == "Halferly")
            {
                DataSet ds = new DataSet();
                ds = BL.MachMainselectDs("HalferlyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                        int Count = 0;
                        String MonthlyCount = "";
                        MonthlyCount = ds.Tables[0].Rows[0]["HalferlyCount"].ToString();
                        Count = Convert.ToInt32(MonthlyCount);
                        if (Count > 0)
                        {
                            MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        }
                        else
                        {
                            FlxMainSchedule.Rows.Count = 1;
                            FlxMainSchedule.Rows.Fixed = 1;
                            FlxMainSchedule.Cols.Count = 1;
                            FlxMainSchedule.Rows.Count = 3;
                            FlxMainSchedule[0, 0] = "Halferly";
                            FlxMainSchedule[1, 0] = "Apr-Sep";
                            FlxMainSchedule[2, 0] = "Oct-Mar";
                            C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                            colum.DataType = typeof(DateTime);
                            colum.Caption = "Select Date";
                        }
            }

            if (TxtSchedule.Text == "Yearly")
            {
                DataSet ds = new DataSet();
                ds = BL.MachMainselectDs("YearlyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                int Count = 0;
                String MonthlyCount = "";
                MonthlyCount = ds.Tables[0].Rows[0]["YearlyCount"].ToString();
                Count = Convert.ToInt32(MonthlyCount);
                if (Count > 0)
                {
                    MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                }
                else
                {
                    FlxMainSchedule.Rows.Count = 1;
                    FlxMainSchedule.Rows.Fixed = 1;
                    FlxMainSchedule.Cols.Count = 1;
                    FlxMainSchedule.Rows.Count = 2;
                    FlxMainSchedule[0, 0] = "Yearly";
                    FlxMainSchedule[1, 0] = "Acc Year";
                    C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                    colum.DataType = typeof(DateTime);
                    colum.Caption = "Select Date";
                }
            }
            if (FlxMainSchedule.Rows.Count > 0)
            {
                FlxMainSchedule.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
                FlxMainSchedule.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            }
            FlxMainSchedule.AllowSorting = AllowSortingEnum.None;
            FlxMainSchedule.AutoSizeCols();

        }

        private void cbomonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbomonth.SelectedIndex > 2)
            {
               txtyear.Text = MdlAuto.StrAccYear.Substring(0, 4);
            }
            else
            {
                txtyear.Text = MdlAuto.StrAccYear.Substring(5, 4);
            }
            FlxMainSchedule.Rows.Count = 1;
        }

        private void FlxMainSchedule_Validated(object sender, EventArgs e)
        {
                 if (TxtSchedule.Text == "Monthly")
            {
                Calendar calendar = CultureInfo.CurrentCulture.Calendar;
                int SelectRow = FlxMainSchedule.RowSel;
                if (SelectRow > 0)
                {
                    if (FlxMainSchedule.Rows.Count > 1)
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                        {

                            string month = (string)FlxMainSchedule[SelectRow, 0];
                            DateTime dt = DateTime.ParseExact(month, "MMM", CultureInfo.InvariantCulture);
                            int month1 = dt.Month;
                            if (3 < month1 && month1 <= 12)
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                string a = Convert.ToString(SW.STGenAccYear().Substring(0, 4));
                                string b = (txtyear.Text.Substring(0, 4));
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {

                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (month1 == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please select the Correct Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            if (0 < month1 && month1 <= 3)
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                string a = Convert.ToString(SW.STGenAccYear().Substring(5, 4));
                                string b = (txtyear.Text.Substring(5, 4));
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {

                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (month1 == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please select the Correct Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                        }
                    }
                }
            }
            if (TxtSchedule.Text == "Weekly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {
                        String SelectDate;
                        int SelectMonth;
                        String Year = "";

                        DateTime First = new DateTime();


                        string month = cbomonth.SelectedItem.ToString();
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        First = Convert.ToDateTime(SelectDate);
                        Year = First.Year.ToString();
                        DateTime dt = DateTime.ParseExact(month, "MMM", CultureInfo.InvariantCulture);
                        int month1 = dt.Month;
                        if (3 < month1 && month1 <= 12)
                        {
                            string y1 = "";
                            if (BtnSubmit.Text == "&Submit")
                            {
                                y1 = txtyear.Text;
                            }
                            else
                            {
                                y1 = (txtyear.Text).Substring(0, 4);
                            }
                            if (y1 == Year)
                            {
                                
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    string WeekNo=FlxMainSchedule[SelectRow,0].ToString();
                                   string s = (WeekNo.Substring(5, 2));
                                   int SelectValue = int.Parse(s);
                                    if (month1 == SelectMonth)
                                    {

                                        //int SelectValue = 1;
                                        if (SelectValue == GetWeekNumber(First))
                                        {

                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Corresponding Week Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                               
                            }
                            else
                            {
                                MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                int Row = FlxMainSchedule.RowSel;
                                int Col = FlxMainSchedule.ColSel;
                                FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if (0 < month1 && month1 <= 3)
                        {
                            string y1 = "";
                            if (BtnSubmit.Text == "&Submit")
                            {
                                y1 = txtyear.Text;
                            }
                            else
                            {
                                y1 = (txtyear.Text).Substring(5, 4);
                            }
                            if (y1== Year)
                            {
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    string WeekNo = FlxMainSchedule[SelectRow, 0].ToString();
                                    string s = (WeekNo.Substring(5, 2));
                                    int SelectValue = int.Parse(s);
                                    if (month1 == SelectMonth)
                                    {

                                        //int SelectValue = 1;
                                        if (SelectValue == GetWeekNumber(First))
                                        {

                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Corresponding Week Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }

                            }
                            else
                            {
                                MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                int Row = FlxMainSchedule.RowSel;
                                int Col = FlxMainSchedule.ColSel;
                                FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                            }
                        }

                    }
                }
            }

            if (TxtSchedule.Text == "Quarterly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {

                        String SelectDate;
                        int SelectMonth;
                        string SelectYear;
                        string s;
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        if (!String.IsNullOrEmpty(SelectDate))
                        {

                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            SelectYear = (SelectDate.Substring(6, 4));
                            s = FlxMainSchedule[SelectRow, 0].ToString();


                            if (s == "Jan-Mar")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(5, 4))
                                {
                                    if (0 < SelectMonth && SelectMonth <= 3)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Apr-Jun")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (3 < SelectMonth && SelectMonth <= 6)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Jul-Sep")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (6 < SelectMonth && SelectMonth <= 9)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Oct-Dec")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (9 < SelectMonth && SelectMonth <= 12)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            
                        }
                    }
                }
            }
            if (TxtSchedule.Text == "Halferly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {

                        String SelectDate;
                        int SelectMonth;
                        string SelectYear;
                        string s;
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        if (!String.IsNullOrEmpty(SelectDate))
                        {

                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            SelectYear = (SelectDate.Substring(6, 4));
                            s = FlxMainSchedule[SelectRow, 0].ToString();


                            if (s == "Oct-Mar")
                            {

                                if (0 < SelectMonth && SelectMonth <= 3)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(5, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (9 < SelectMonth && SelectMonth <= 12)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Apr-Sep")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (3 < SelectMonth && SelectMonth <= 9)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                        }
                    }
                }
            }

            if (TxtSchedule.Text == "Yearly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {

                        String SelectDate;
                        int SelectMonth;
                        string SelectYear;
                        string s;
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        if (!String.IsNullOrEmpty(SelectDate))
                        {
                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            SelectYear = (SelectDate.Substring(6, 4));
                            s = FlxMainSchedule[SelectRow, 0].ToString();

                                if (0 < SelectMonth && SelectMonth <= 3)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(5, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                if (3 < SelectMonth && SelectMonth <= 12)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                        }
                    }
                }
            }

        
        }
        private int GetWeekNumber(DateTime date)
        {
            DateTime beginningOfMonth = new DateTime(date.Year, date.Month, 1);

            while (date.Date.AddDays(1).DayOfWeek != CultureInfo.CurrentCulture.DateTimeFormat.FirstDayOfWeek)
                date = date.AddDays(1);

            return (int)Math.Truncate((double)date.Subtract(beginningOfMonth).TotalDays / 7f) + 1;
        } 

        private void FlxMainSchedule_LeaveCell(object sender, EventArgs e)
        {
            if (TxtSchedule.Text == "Monthly")
            {
                Calendar calendar = CultureInfo.CurrentCulture.Calendar;
                int SelectRow = FlxMainSchedule.RowSel;
                if (SelectRow > 0)
                {
                    if (FlxMainSchedule.Rows.Count > 1)
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                        {

                            string month = (string)FlxMainSchedule[SelectRow, 0];
                            DateTime dt = DateTime.ParseExact(month, "MMM", CultureInfo.InvariantCulture);
                            int month1 = dt.Month;
                            if (3 < month1 && month1 <= 12)
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                string a = Convert.ToString(SW.STGenAccYear().Substring(0, 4));
                                string b = (txtyear.Text.Substring(0, 4));
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {

                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (month1 == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please select the Correct Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            if (0 < month1 && month1 <= 3)
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                string a = Convert.ToString(SW.STGenAccYear().Substring(5, 4));
                                string b = (txtyear.Text.Substring(5, 4));
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {

                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (month1 == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please select the Correct Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                        }
                    }
                }
            }
            if (TxtSchedule.Text == "Weekly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {
                        String SelectDate;
                        int SelectMonth;
                        String Year = "";

                        DateTime First = new DateTime();


                        string month = cbomonth.SelectedItem.ToString();
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        First = Convert.ToDateTime(SelectDate);
                        Year = First.Year.ToString();
                        DateTime dt = DateTime.ParseExact(month, "MMM", CultureInfo.InvariantCulture);
                        int month1 = dt.Month;
                
                        if (3 < month1 && month1 <= 12)
                        {
                            string y1="";
                            if (BtnSubmit.Text == "&Submit")
                            {
                                y1 = txtyear.Text;
                            }
                            else
                            {
                                y1 = (txtyear.Text).Substring(0, 4);
                            }
                            if (y1 == Year)
                            {
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    string WeekNo=FlxMainSchedule[SelectRow,0].ToString();
                                   string s = (WeekNo.Substring(5, 2));
                                   int SelectValue = int.Parse(s);
                                    if (month1 == SelectMonth)
                                    {

                                        //int SelectValue = 1;
                                        if (SelectValue == GetWeekNumber(First))
                                        {

                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Corresponding Week Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                               
                            }
                            else
                            {
                                MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                int Row = FlxMainSchedule.RowSel;
                                int Col = FlxMainSchedule.ColSel;
                                FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if (0 < month1 && month1 <= 3)
                        {
                            string y1 = "";
                            if (BtnSubmit.Text == "&Submit")
                            {
                                y1 = txtyear.Text;
                            }
                            else
                            {
                                y1 = (txtyear.Text).Substring(5, 4);
                            }
                            if (y1 == Year)
                            {
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    string WeekNo = FlxMainSchedule[SelectRow, 0].ToString();
                                    string s = (WeekNo.Substring(5, 2));
                                    int SelectValue = int.Parse(s);
                                    if (month1 == SelectMonth)
                                    {

                                        //int SelectValue = 1;
                                        if (SelectValue == GetWeekNumber(First))
                                        {

                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Corresponding Week Date", SW.strCompanyName);
                                            int Row = FlxMainSchedule.RowSel;
                                            int Col = FlxMainSchedule.ColSel;
                                            FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }

                            }
                            else
                            {
                                MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                int Row = FlxMainSchedule.RowSel;
                                int Col = FlxMainSchedule.ColSel;
                                FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                            }
                        }

                    }
                }
            }

            if (TxtSchedule.Text == "Quarterly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {

                        String SelectDate;
                        int SelectMonth;
                        string SelectYear;
                        string s;
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        if (!String.IsNullOrEmpty(SelectDate))
                        {

                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            SelectYear = (SelectDate.Substring(6, 4));
                            s = FlxMainSchedule[SelectRow, 0].ToString();


                            if (s == "Jan-Mar")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(5, 4))
                                {
                                    if (0 < SelectMonth && SelectMonth <= 3)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Apr-Jun")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (3 < SelectMonth && SelectMonth <= 6)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Jul-Sep")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (6 < SelectMonth && SelectMonth <= 9)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Oct-Dec")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (9 < SelectMonth && SelectMonth <= 12)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            
                        }
                    }
                }
            }
            if (TxtSchedule.Text == "Halferly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {

                        String SelectDate;
                        int SelectMonth;
                        string SelectYear;
                        string s;
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        if (!String.IsNullOrEmpty(SelectDate))
                        {

                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            SelectYear = (SelectDate.Substring(6, 4));
                            s = FlxMainSchedule[SelectRow, 0].ToString();


                            if (s == "Oct-Mar")
                            {

                                if (0 < SelectMonth && SelectMonth <= 3)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(5, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (9 < SelectMonth && SelectMonth <= 12)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            if (s == "Apr-Sep")
                            {
                                if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                {
                                    if (3 < SelectMonth && SelectMonth <= 9)
                                    {

                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Corresponding Month Date", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                    int Row = FlxMainSchedule.RowSel;
                                    int Col = FlxMainSchedule.ColSel;
                                    FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                        }
                    }
                }
            }

            if (TxtSchedule.Text == "Yearly")
            {
                int SelectRow = FlxMainSchedule.RowSel;
                if (FlxMainSchedule.Rows.Count > 1 && SelectRow > 0)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[SelectRow, 1])))
                    {

                        String SelectDate;
                        int SelectMonth;
                        string SelectYear;
                        string s;
                        SelectDate = Convert.ToString(FlxMainSchedule[SelectRow, 1]);
                        if (!String.IsNullOrEmpty(SelectDate))
                        {
                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            SelectYear = (SelectDate.Substring(6, 4));
                            s = FlxMainSchedule[SelectRow, 0].ToString();

                                if (0 < SelectMonth && SelectMonth <= 3)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(5, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                if (3 < SelectMonth && SelectMonth <= 12)
                                {
                                    if (SelectYear == MdlAuto.StrAccYear.Substring(0, 4))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxMainSchedule.RowSel;
                                        int Col = FlxMainSchedule.ColSel;
                                        FlxMainSchedule.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                        }
                    }
                }
            }

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    //if ((TxtSchedule.Text == "Daily") || (TxtSchedule.Text == "Weekly"))
                    //{
                    //    cbomonth.Tag = "S Month";
                    //}
                    if (SW.ValidateForm(this))
                    {
                        //if (SW.SWFlxGridValidate(FlxMainSchedule))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                StrAction = "Cancel";
                                SW.SWFormButtonStatus(this, StrAction);

                                SW.SWCntrlsClear(this);
                                //FillGrid("Show");
                                //FillGrid("Fill");
                                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            }
                        }
                    }

                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text != "&Submit")
                    {
                        if (SW.ChkReverseData("This Maintenance ScheduleNo", "Tbl_EmployeeAssigningDt", "EntryNo", TxtLocCode.Text + txtEntryNo.Text + "/" + txtAccYear.Text, "", "", "Employee Assigning") == false)
                        {
                            return;
                        }
                        else
                        {
                            if (SW.ValidateForm(this))
                            {
                                // if (SW.SWFlxGridValidate(FlxMainSchedule))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        StrAction = "Cancel";
                                        SW.SWFormButtonStatus(this, StrAction);
                                        SW.SWCntrlsClear(this);
                                        // FillGrid("Show");
                                        //FillGrid("Fill");
                                    }
                                }
                            }

                        }
                    }
                }
               
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(String Type)
        {
            
            string com = TxtSchedule.Text;
            string month = "";
            if (TxtSchedule.Text == "Daily" || TxtSchedule.Text == "Weekly")
            {
                if (cbomonth.Text == "")
                {
                    MessageBox.Show("Month Should Not Be Empty", SW.strCompanyName);
                    cbomonth.Focus();
                }
                else
                {
                    month = cbomonth.SelectedItem.ToString();
                }
            }
            else
            {
                month = "0";
            }


           // if (TxtSchedule.Text == "Daily")
           
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();

                DataRow DRow = null;
                if (StrAction == "Save")
                {
                    CodeGen();
                    if (SW.ChkRepeatData("Tbl_MachMainScheduleHd", "EntryNo", txtEntryNo.Text) == false)
                    {
                        return;
                    }
                }
                else if (StrAction == "Update")
                {
                    _intInc_No = Convert.ToInt32(txtEntryNo.Text.Substring(1, 4));
                }

                DtData.Columns.Add(new DataColumn("SchFlag", typeof(String)));
                DtData.Columns.Add(new DataColumn("Date", typeof(String)));
                DtData.Columns.Add(new DataColumn("Machinecode", typeof(String)));

                for (int i = 1; i < FlxMainSchedule.Rows.Count-1; i++)
                {
                    if (TxtSchedule.Text == "Daily")
                    {
                      
                        for (int j = 1; j < FlxMainSchedule.Cols.Count-1; j++)
                        {
                            if ((Convert.ToBoolean(FlxMainSchedule[i + 1, j + 1])) == true)
                            {
                                DRow = DtData.NewRow();
                                DRow["SchFlag"] = Convert.ToString(FlxMainSchedule[1, j + 1]);
                                DRow["Date"] = Convert.ToString(FlxMainSchedule[0, j + 1]);
                                DRow["Machinecode"] = Convert.ToString(FlxMainSchedule[i + 1,0]);
                                DtData.Rows.Add(DRow);
                            }
                        }
                    }
                    else
                    {

                        DRow = DtData.NewRow();
                        string m=Convert.ToString(FlxMainSchedule[i, 1]);
                        if (!string.IsNullOrEmpty(m))
                        {
                            DRow["SchFlag"] = Convert.ToString(FlxMainSchedule[i, 0]);
                            DRow["Date"] = Convert.ToString(FlxMainSchedule[i, 1]);
                            DtData.Rows.Add(DRow);
                        }
                    }
                  
                }
                DtAllocate = DtData;
                string com1 = "";
                String Check="";
                if (ChkBox.Checked == true)
                {
                    Check = "1";
                }
                else
                {
                    Check = "0";
                }

                com1 = TxtLocCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
                DtInsert = BL.InsertMacMainSch(MaintenCategory, TxtMainType.Text, Type, TxtSchedule.Text, month, txtyear.Text, TxtMachiNo.Text, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), com1.ToString(), txtenqdate.Text, Convert.ToString(_intInc_No), txtAccYear.Text, TxtLocCode.Text, TxtDummyNo.Text,Check);
                ErrorResult = BL.checkErrorinDatatable(DtInsert);

                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + Convert.ToString(com1) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    int Rowcount = FlxMainSchedule.Rows.Count;
                    FlxMainSchedule.Rows.Count = Rowcount;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CodeGen();
                    FlxMainSchedule.Rows.Count = 1;
                    //dst.Rows.Clear();
                    cbomonth.Enabled = true;
                    TxtSchedule.Enabled = true;
                    //txtyear.ReadOnly = false;
                    BtnProcess.Enabled = true;
                    TxtLocCode.Focus();
                    cbomonth.Text = "";
                    cbomonth.Visible = false;
                    lblMonth.Visible = false;
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //FlxGrdMacMainSch.Rows.Count = 1;
                    //FlxGrdMacMainSch.Rows.Count = 2;
                    

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntry.Clear();
                FillGrid("Show");
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SFlxGrdMainSch_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMainSch.MouseRow > 0)
            {
               
                FlxMainSchedule.Select(-1, -1);
                int selectedRow = SFlxGrdMainSch.Row;

                if (SFlxGrdMainSch.ColSel == 6)
                {
                    SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        dateTimePicker1.Enabled = false;
                    }
                    else
                    {
                        dateTimePicker1.Enabled = true;
                    }
                    string sp = (Convert.ToString(SFlxGrdMainSch[selectedRow, 3]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    txtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
                    txtAccYear.Text = sps[1].ToString();
                    SelEntNo = Convert.ToString(SFlxGrdMainSch[selectedRow, 3]);
                    if (!SW.ChkReverseData("This Maintenance ScheduleNo", "Tbl_MainScheduleConfHd", "SchEntryNo", sp, "", "", "Maintenance Schedule Confirmation"))
                    {
                        BtnSubmit.Enabled = false;
                    }
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DisplayMainSchHeaderTable();
                    BtnProcess.Enabled = false;
                    if (TxtSchedule.Text == "Daily")
                    {
                        DisplayDtTable("MainSchSelectDt", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), TxtMachiNo.Text, TxtSchedule.Text, txtyear.Text, MaintenCategory, TxtMainType.Text);
                    }
                    if (TxtSchedule.Text != "Daily")
                    {
                        DisplayDtTable("MainSchSelectDt", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), TxtMachiNo.Text, TxtSchedule.Text, txtyear.Text, MaintenCategory, TxtMainType.Text);
                    }
                    TbCtrlMainSch.SelectedTab = Add;
                    SFlxGrdMainSch.Col = 1;
                    //FlxGrdMacMainSch.Col = 1;
                    TxtLocCode.Focus();
                    //cbomonth.Visible = false;
                    //lblMonth.Visible = false;
                    //FlxGrdMacMainSch.Rows.Count = 1;
                    //FlxGrdMacMainSch.Rows.Count = 2;
                }

                else if (SFlxGrdMainSch.ColSel == 7)
                {
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}
                    SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                    SFlxGrdMainSch.Col = 1;
                    if (SW.ChkReverseData("This Schedule Entry No", "Tbl_MainScheduleConfHd", "SchEntryNo", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), "", "", "Maintenance Schedule Confirmation"))
                    {
                        if (SW.ChkReverseData("This Schedule Entry No", "Tbl_EmployeeAssigningDt", "EntryNo", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), "", "", "Employee Assigning"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String DSchNo = Convert.ToString(SFlxGrdMainSch[selectedRow, 3]);
                                string TempSchNo = SW.SWGet_Name("EntryNo", "Tbl_MachMainScheduleHd", "EntryNo", DSchNo);
                                if (DSchNo == TempSchNo)
                                {
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Delete";
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    String SchType = SW.SWGet_Name("SchType", "Tbl_MachMainScheduleHd", "EntryNo", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]));
                                    DeleteDtData = BL.MachMainselect("Delete", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), Convert.ToString(SFlxGrdMainSch[selectedRow, 4]), SchType, "", "", MaintenCategory, Convert.ToString(SFlxGrdMainSch[selectedRow, 2]), "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        FlxMainSchedule.Rows.Count = 1;
                                        //FlxMainSchedule.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Cancel";
                                        SW.SWFormButtonStatus(this, "Cancel");
                                        BtnProcess.Enabled = true;
                                        TxtLocCode.Focus();
                                        cbomonth.Visible = false;
                                        lblMonth.Visible = false;
                                        if (SFlxGrdMainSch.Rows.Count > 1)
                                        {
                                            FillGrid("Show");

                                            FillGrid("Fill");
                                            // FlxGrdMacMainSch.Col = 1;
                                            TxtLocCode.Focus();
                                            cbomonth.Visible = false;
                                            lblMonth.Visible = false;
                                        }
                                        else
                                        {
                                            FillGrid("Show");

                                            FillGrid("Fill");
                                            // FlxGrdMacMainSch.Col = 1;
                                            BtnProcess.Enabled = true;
                                            TxtLocCode.Focus();
                                            cbomonth.Visible = false;
                                            lblMonth.Visible = false;
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                    FillGrid("Show");

                                    FillGrid("Fill");
                                    //FlxGrdMacMainSch.Col = 1;
                                    TxtLocCode.Focus();
                                    cbomonth.Visible = false;
                                    lblMonth.Visible = false;
                                }
                            }
                        }
                    }
                }

            }
        }
        public void DisplayMainSchHeaderTable()
        {
            try
            {
                string com;
                com = TxtSchedule.Text;
                DataTable dt = new DataTable();
                dt = BL.MachMainselect("MainSchSelectParticular", SelEntNo, "", "", "", "", "", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    txtenqdate.Text = Convert.ToDateTime(dt.Rows[0]["Entry_Date"]).ToString("dd/MM/yyyy");
                    MaintenCategory = dt.Rows[0]["MainCode"].ToString();
                    TxtMainCategory.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[0]["MainCode"].ToString());
                    TxtMainType.Text = dt.Rows[0]["MainType"].ToString();
                    TxtSchedule.Text = dt.Rows[0]["SchType"].ToString();
                    TxtSchedule.Enabled = false;
                  
                    cbomonth.Text = dt.Rows[0]["SchMonth"].ToString();
                    if (TxtSchedule.Text == "Daily")
                    {
                        txtyear.Text = dt.Rows[0]["SchYear"].ToString();
                    }
                    else
                    {
                        txtyear.Text = MdlAuto.StrAccYear;
                    }
                    
                    TxtMachiNo.Text = dt.Rows[0]["ItemCode"].ToString();
                    TxtMachiName.Text = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[0]["ItemCode"].ToString());
                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                    TxtDummyNo.Text = dt.Rows[0]["DummyNo"].ToString();
                    if (dt.Rows[0]["SelectAll"].ToString() == "1")
                    {
                        ChkBox.Checked = true;
                    }
                    else
                    {
                        ChkBox.Checked = false;
                    }
                }

                if (TxtSchedule.Text == "Monthly" || TxtSchedule.Text == "Quarterly" || TxtSchedule.Text == "Halferly" || TxtSchedule.Text == "Yearly")
                {
                    lblMonth.Visible = false;
                    cbomonth.Visible = false;
                    lbls3.Visible = false;
                    txtyear.Focus();
                    CodeGen();
                }
                else
                {
                    lblMonth.Visible = true;
                    cbomonth.Visible = true;
                    lbls3.Visible = true;
                    cbomonth.Enabled= false;
                   // cbomonth.SelectedIndex = 0;
                   // cbomonth.Focus();

                }
                int Rowcount = FlxMainSchedule.Rows.Count;
                FlxMainSchedule.Rows.Count = Rowcount;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String Type, String EntryNo, String MachineCode, String ScheduleType, String Year, String MainCategory, String MainType)
        {
            try
            {
         
                string com;
                com = TxtSchedule.Text; ;

                    dt1 = BL.MachMainselect(Type, EntryNo, MachineCode, ScheduleType, "", Year, MainCategory, MainType, "", "");

                if (dt1.Rows.Count > 0)
                {
                    
                    if (TxtSchedule.Text == "Daily")
                    {
                                if (cbomonth.SelectedIndex == -1)
                                {
                                    MessageBox.Show("Select the Month");
                                    return;
                                }
                                FlxMainSchedule.Rows.Count = 2;
                                FlxMainSchedule.Rows.Fixed = 2;
                                FlxMainSchedule.Cols.Count = 2;
                                FlxMainSchedule[0, 1] = "Machine Name";
                                FlxMainSchedule[0, 0] = "Machine Code";
                                FlxMainSchedule[1, 1] = "Machine Name";
                                FlxMainSchedule[1, 0] = "Machine Code";
                                FlxMainSchedule.AllowMerging = AllowMergingEnum.RestrictCols;
                                FlxMainSchedule.Cols[0].AllowMerging = true;
                                FlxMainSchedule.Cols[1].AllowMerging = true;

                                //FlxMainSchedule[0, 2] = " Select ";
                                int year = int.Parse(txtyear.Text);
                                string month = cbomonth.SelectedItem.ToString();
                                DateTime dt = DateTime.ParseExact(month, "MMM", CultureInfo.InvariantCulture);
                                int month1 = dt.Month;
                                int DayCount = System.DateTime.DaysInMonth(year, month1);
                                DataSet ds1 = new DataSet();
                                string Code = SW.SWGet_Name("MainCode", "Tbl_MainType", "MainName", TxtMainCategory.Text);
                                ds1 = BL.MachMainselectDs("ItemCode", "", "", "", "", "", Code, TxtMainType.Text);
                                for (int i = 1; i <= DayCount; i++)
                                {
                                    FlxMainSchedule.Cols.Add();
                                    FlxMainSchedule[0, FlxMainSchedule.Cols.Count - 1] = i + "/" + month1 + "/" + year;
                                    string day = Convert.ToDateTime(FlxMainSchedule[0, FlxMainSchedule.Cols.Count - 1]).DayOfWeek.ToString();
                                    FlxMainSchedule[1, FlxMainSchedule.Cols.Count - 1] = day;
                                }
                                if (ds1.Tables[0].Rows.Count > 0)
                                {
                                    for (int j = 0; j < ds1.Tables[0].Rows.Count; j++)
                                    {
                                        FlxMainSchedule.Rows.Add();
                                        FlxMainSchedule[j + 2, 0] = ds1.Tables[0].Rows[j]["ItemCode"].ToString();
                                        FlxMainSchedule[j + 2, 1] = ds1.Tables[0].Rows[j]["ItemName"].ToString();
                                    }
                                }
                                for (int k = 2; k < FlxMainSchedule.Cols.Count; k++)
                                {
                                    FlxMainSchedule.Cols[k].DataType = typeof(Boolean);
                                }
                                for (int i = 0; i < dt1.Rows.Count; i++)
                                 {
                                    string a;
                                    string c;
                                    for (int j = 0; j < FlxMainSchedule.Rows.Count - 2; j++)
                                    {
                                        for (int k = 0; k < FlxMainSchedule.Cols.Count - 2; k++)
                                        {
                                            a = Convert.ToDateTime(dt1.Rows[i]["SelectDate"]).ToString("dd/MM/yyyy");
                                            string b = Convert.ToDateTime(FlxMainSchedule[0, k + 2]).ToString("dd/MM/yyyy");
                                            c = dt1.Rows[i]["MachineCode"].ToString();
                                            string d = FlxMainSchedule[j + 2, 0].ToString();
                                            if (b == a && c == d)
                                            {
                                                FlxMainSchedule[j + 2, k + 2] = true;
                                            }
                                        }
                                    }
                                }


                    }

                    if (TxtSchedule.Text == "Monthly")
                    {
                        FlxMainSchedule.Rows.Count = 1;
                        FlxMainSchedule.Rows.Fixed = 1;
                        FlxMainSchedule.Cols.Count = 1;
                        FlxMainSchedule.Rows.Count = 13;
                        FlxMainSchedule[0, 0] = "Month";
                        FlxMainSchedule[1, 0] = "Jan";
                        FlxMainSchedule[2, 0] = "Feb";
                        FlxMainSchedule[3, 0] = "Mar";
                        FlxMainSchedule[4, 0] = "Apr";
                        FlxMainSchedule[5, 0] = "May";
                        FlxMainSchedule[6, 0] = "Jun";
                        FlxMainSchedule[7, 0] = "Jul";
                        FlxMainSchedule[8, 0] = "Aug";
                        FlxMainSchedule[9, 0] = "Sep";
                        FlxMainSchedule[10, 0] = "Oct";
                        FlxMainSchedule[11, 0] = "Nov";
                        FlxMainSchedule[12, 0] = "Dec";
                        C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                        colum.DataType = typeof(DateTime);
                        colum.Caption = "Select Date";

                        for (int i = 0; i < FlxMainSchedule.Rows.Count - 1; i++)
                        {
                            string a;
                            for (int j = 0; j < dt1.Rows.Count; j++)
                            {
                                a = dt1.Rows[j]["SchFlag"].ToString();
                                string b = FlxMainSchedule[i + 1, 0].ToString();
                                if (b == a)
                                {
                                    FlxMainSchedule[i + 1, 1] = dt1.Rows[j]["SelectDate"].ToString(); ;
                                }
                            }
                        }

                    }

                    if (TxtSchedule.Text == "Weekly")
                    {
                        FlxMainSchedule.Rows.Count = 1;
                        FlxMainSchedule.Rows.Fixed = 1;
                        FlxMainSchedule.Cols.Count = 1;
                        FlxMainSchedule[0, 0] = "Weeks";
                        txtAccYear.Text = dt1.Rows[0]["SchYear"].ToString();
                        cbomonth.Text = dt1.Rows[0]["SchMonth"].ToString();
                        DateTime today =new DateTime();
                        //today = Convert.ToDateTime(1 + "/" + cbomonth.SelectedItem.ToString() + "/" + txtyear.Text);
                        today = Convert.ToDateTime(1 + "/" + dt1.Rows[0]["SchMonth"].ToString() + "/" + dt1.Rows[0]["SchYear"].ToString());
                        int daysInMonth = DateTime.DaysInMonth(today.Year, today.Month);
                        DateTime firstOfMonth = new DateTime(today.Year, today.Month, 1);
                        int firstDayOfMonth = (int)firstOfMonth.DayOfWeek;
                        int weeksInMonth = (int)Math.Ceiling((firstDayOfMonth + daysInMonth) / 7.0);
                        for (int i = 1; i <= weeksInMonth; i++)
                        {
                            FlxMainSchedule.Rows.Add();
                            FlxMainSchedule[i, 0] = " Week " + i;
                        }
                        C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                        colum.DataType = typeof(DateTime);
                        colum.Caption = "Select Date";
                        for (int i = 0; i < FlxMainSchedule.Rows.Count - 1; i++)
                        {
                            string a;
                            for (int j = 0; j < dt1.Rows.Count; j++)
                            {
                                a = dt1.Rows[j]["SchFlag"].ToString();
                                string b = FlxMainSchedule[i + 1, 0].ToString();
                                if (b == a)
                                {
                                    FlxMainSchedule[i + 1, 1] = dt1.Rows[j]["SelectDate"].ToString(); ;
                                }
                            }
                        }

                    }
                    if (TxtSchedule.Text == "Quarterly")
                    {
                        FlxMainSchedule.Rows.Count = 1;
                        FlxMainSchedule.Rows.Fixed = 1;
                        FlxMainSchedule.Cols.Count = 1;
                        FlxMainSchedule.Rows.Count = 5;
                        FlxMainSchedule[0, 0] = "Quarterly";
                        FlxMainSchedule[1, 0] = "Jan-Mar";
                        FlxMainSchedule[2, 0] = "Apr-Jun";
                        FlxMainSchedule[3, 0] = "Jul-Sep";
                        FlxMainSchedule[4, 0] = "Oct-Dec";
                        C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                        colum.DataType = typeof(DateTime);
                        colum.Caption = "Select Date";
                        for (int i = 0; i < FlxMainSchedule.Rows.Count - 1; i++)
                        {
                            string a;
                            for (int j = 0; j < dt1.Rows.Count; j++)
                            {
                                a = dt1.Rows[j]["SchFlag"].ToString();
                                string b = FlxMainSchedule[i + 1, 0].ToString();
                                if (b == a)
                                {
                                    FlxMainSchedule[i + 1, 1] = dt1.Rows[j]["SelectDate"].ToString(); ;
                                }
                            }
                        }
                    }
                    if (TxtSchedule.Text == "Halferly")
                    {
                        FlxMainSchedule.Rows.Count = 1;
                        FlxMainSchedule.Rows.Fixed = 1;
                        FlxMainSchedule.Cols.Count = 1;
                        FlxMainSchedule.Rows.Count = 3;
                        FlxMainSchedule[0, 0] = "Halferly";
                        FlxMainSchedule[1, 0] = "Apr-Sep";
                        FlxMainSchedule[2, 0] = "Oct-Mar";
                        C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                        colum.DataType = typeof(DateTime);
                        colum.Caption = "Select Date";
                        for (int i = 0; i < FlxMainSchedule.Rows.Count - 1; i++)
                        {
                            string a;
                            for (int j = 0; j < dt1.Rows.Count; j++)
                            {
                                a = dt1.Rows[j]["SchFlag"].ToString();
                                string b = FlxMainSchedule[i + 1, 0].ToString();
                                if (b == a)
                                {
                                    FlxMainSchedule[i + 1, 1] = dt1.Rows[j]["SelectDate"].ToString(); 
                                }
                            }
                        }
                    }
                    if (TxtSchedule.Text == "Yearly")
                    {
                        FlxMainSchedule.Rows.Count = 1;
                        FlxMainSchedule.Rows.Fixed = 1;
                        FlxMainSchedule.Cols.Count = 1;
                        FlxMainSchedule.Rows.Count = 2;
                        FlxMainSchedule[0, 0] = "Yearly";
                        FlxMainSchedule[1, 0] = "Acc Year";
                        C1.Win.C1FlexGrid.Column colum = FlxMainSchedule.Cols.Add();
                        colum.DataType = typeof(DateTime);
                        colum.Caption = "Select Date";
                        FlxMainSchedule[1, 1] = dt1.Rows[0]["SelectDate"].ToString(); 

                    }

                }
                // FlxGrdMacMainSch.Rows.Count = FlxGrdMacMainSch.Rows.Count-1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainSchedule");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_Enter(object sender, EventArgs e)
        {
            LblSHelp2.Visible = true;
        }

        private void TxtSEntry_Leave(object sender, EventArgs e)
        {
            LblSHelp2.Visible = false;
        }

        private void TxtSEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainSchedule");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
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

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainSchedule");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (TxtSEntry.Text != "")
            {
                SFlxGrdMainSch.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.MachMainselect("MainSchSelectParticular", TxtSEntry.Text, "", "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        SFlxGrdMainSch.Rows.Add();
                        SFlxGrdMainSch[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                        SFlxGrdMainSch[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
                        SFlxGrdMainSch[i + 1, 3] = dt.Rows[i]["EntryNo"].ToString();
                        SFlxGrdMainSch[i + 1, 4] = dt.Rows[i]["ItemCode"].ToString();
                        SFlxGrdMainSch[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        SFlxGrdMainSch[i + 1, 8] = dt.Rows[i]["MainCode"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(SFlxGrdMainSch);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);

                    FlxMainSchedule.Rows.Count = 1;
                    //CodeGen();
                    //FlxGrdMacMainSch.Rows.Count = 2;
                    StrAction = "Save";
                    if (StrAction == "Save")
                    {
                        dateTimePicker1.Enabled = true;
                    }
                    else
                    {
                        dateTimePicker1.Enabled = false;
                    }
                    FillGrid("Show");
                    TxtMainCategory.Focus();
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //CodeGen();
                    dt1.Rows.Clear();
                    cbomonth.Enabled = true;
                    TxtSchedule.Enabled = true;
                    txtyear.ReadOnly = false;
                    BtnProcess.Enabled = true;
                    TxtLocCode.Focus();
                    cbomonth.Text = "";
                    cbomonth.Visible = false;
                    lblMonth.Visible = false;
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlMainSch_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlMainSch.SelectedTab.Text == "Edit")
                {
                    TxtSEntry.Clear();
                    FillGrid("Fill");
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachiNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSchedule_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if ((TxtMainType.Text != "") && (TxtMainCategory.Text != ""))
                {
                    //if (StrAction == "Save")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (TxtMainCategory.Text == "")
                {
                    MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
                    TxtMainCategory.Focus();
                }

            }   
        }

        private void TxtSchedule_Enter(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
               label9.Visible = true;
            }
        }

        private void TxtSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if ((TxtMainType.Text != "") && (TxtMainCategory.Text != ""))
                    {
                        //if (StrAction == "Save")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else if (TxtMainCategory.Text == "")
                    {
                        MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
                        TxtMainCategory.Focus();
                    }

                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtMachiNo_ImeModeChanged(object sender, EventArgs e)
        {

        }

        private void TxtSchedule_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if ((TxtMainType.Text != "") && (TxtMainCategory.Text != ""))
                {
                    //if (StrAction == "Save")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSch");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (TxtMainCategory.Text == "")
                {
                    MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
                    TxtMainCategory.Focus();
                }

            }
        }

        private void TxtSchedule_Leave(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                label9.Visible = false;
            }
        }

        private void ChkBox_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkBox.Checked == true)
            {
                if (FlxMainSchedule.Rows.Count > 0)
                {
                    for (int i = 1; i < FlxMainSchedule.Rows.Count - 1; i++)
                    {
                        for (int j = 1; j < FlxMainSchedule.Cols.Count - 1; j++)
                        {
                            FlxMainSchedule[i + 1, j + 1] = true;
                        }

                    }
                }

            }
            else
            {
                if (FlxMainSchedule.Rows.Count > 0)
                {
                    for (int i = 1; i < FlxMainSchedule.Rows.Count - 1; i++)
                    {
                        for (int j = 1; j < FlxMainSchedule.Cols.Count - 1; j++)
                        {
                            FlxMainSchedule[i + 1, j + 1] = false;
                        }

                    }
                }
            }
        }

        private void txtyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) &&
        (e.KeyChar != '.'))
            {
                e.Handled = true;
            }
        }

    }
}
