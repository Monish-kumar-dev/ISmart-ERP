using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmMachineBreakDownRpt : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable SelectData = new DataTable();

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
        public FrmMachineBreakDownRpt()
        {
            InitializeComponent();
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            if (Cmbmonth.Text != "")
            {

                Double TotalDowntime = 0, Totaltimeminu = 0, MachineCount = 0, MachineCount1=0;
                GrdSummary.Rows = 2;
                GrdSummary.FixedRows = 2;
                GrdSummary.Cols = 3;
                GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdSummary.Cols - 1, "Machine Break Down Report" + "-" + Cmbmonth.Text +"-"+ TxtYear.Text);
                GrdSummary[1, 0] = "SL.No";
                GrdSummary[1, 1] = "Machine Code";
                GrdSummary[1, 2] = "Machine Name";
                GrdSummary.AutoSizeCols();

                DataTable DtDate = new DataTable();
                DtDate = BL.SelectDates(txtFromDate.Text, TxtToDate.Text);

                if (DtDate.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDate.Rows.Count; i++)
                    {
                        GrdSummary.Cols = GrdSummary.Cols + 1;
                        GrdSummary[1, GrdSummary.Cols - 1] = (Convert.ToDateTime(DtDate.Rows[i]["Date"]).ToString("dd/MM/yyyy"));
                    }
                }
                int colscount = GrdSummary.Cols;
                GrdSummary.Cols = GrdSummary.Cols + 1;
                GrdSummary[1, GrdSummary.Cols - 1] = "Total Down Time in Hrs";
                GrdSummary.Cols = GrdSummary.Cols + 1;
                GrdSummary[1, GrdSummary.Cols - 1] = "Total Down Time in minutes";
                GrdSummary.Cols = GrdSummary.Cols + 1;
                GrdSummary[1, GrdSummary.Cols - 1] = "Machine Available Minutes";
                GrdSummary.Cols = GrdSummary.Cols + 1;
                GrdSummary[1, GrdSummary.Cols - 1] = "Frequency";
                GrdSummary.Cols = GrdSummary.Cols + 1;
                GrdSummary[1, GrdSummary.Cols - 1] = "MTBF in min";
                GrdSummary.Cols = GrdSummary.Cols + 1;
                GrdSummary[1, GrdSummary.Cols - 1] = "MTTR in min";
                GrdSummary.Cols = GrdSummary.Cols + 1;
                GrdSummary[1, GrdSummary.Cols - 1] = "Machine Pland Hrs";
                GrdSummary.Cols = GrdSummary.Cols + 1;

                GrdSummary[1, GrdSummary.Cols - 1] = "Machine Up Time";
                GrdSummary.set_MergeRow(0, true);
                DataTable dt1 = new DataTable();
                DataTable dt2 = new DataTable();
                DataTable dt3 = new DataTable();
                dt = BL.SelectMachineBreakdown("", "", "MachineDetails", txtFromDate.Text, TxtToDate.Text);
                dt1 = BL.SelectMachineBreakdown("", "", "MachineDetailsWithBreak", txtFromDate.Text, TxtToDate.Text);
                dt2 = BL.SelectMachineBreakdown("", "", "Machineworkingdays", txtFromDate.Text, TxtToDate.Text);
                dt3 = BL.SelectMachineBreakdown("", "", "MachineServiceCount", txtFromDate.Text, TxtToDate.Text);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary.Rows = GrdSummary.Rows + 1;
                        GrdSummary[GrdSummary.Rows - 1, 0] = dt.Rows[i]["SINo"].ToString();
                        GrdSummary[GrdSummary.Rows - 1, 1] = dt.Rows[i]["MachineCode"].ToString();

                        MachineCount = Convert.ToDouble(dt.Rows[i]["MachineCount"]);
                    
                        MachineCount1 = MachineCount1 + MachineCount;
                        GrdSummary[GrdSummary.Rows - 1, 2] = dt.Rows[i]["MachineName"].ToString();
                        Double Time = 0, Time1 = 0, Count = 0, Value = 0, value1 = 0;
                        Double DaysCount = 0;
                        if (dt2.Rows.Count > 0)
                        {

                            DaysCount = Convert.ToDouble(dt2.Rows[0]["DayCount"].ToString());
                        }
                        for (int k = 3; k < colscount; k++)
                        {

                            var Results1 = from row in dt1.AsEnumerable()
                                           where ((row.Field<string>("MachineCode") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1])) &&
                                           (row.Field<DateTime>("EntryDate") == Convert.ToDateTime(GrdSummary[1, k])))
                                           select row;

                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdSummary[GrdSummary.Rows - 1, k] = Found1.Rows[0]["ServiceHours"];
                                string sp = Convert.ToString(Found1.Rows[0]["ServiceHours"]);
                                string[] sps;
                                sps = sp.Split(":".ToCharArray());
                                Time = Time + Convert.ToDouble(sps[0]);
                                Time1 = Time1 + Convert.ToDouble(sps[1]);
                                //Count = Count + 1;
                            }

                        }
                        GrdSummary[GrdSummary.Rows - 1, colscount] = Convert.ToString(Time) + ":" + Convert.ToString(Time1);
                        string spNew = Convert.ToString(GrdSummary[GrdSummary.Rows - 1, colscount]);
                        string[] spNew1;
                        spNew1 = spNew.Split(":".ToCharArray());
                        TotalDowntime = TotalDowntime + Convert.ToDouble(spNew1[0]);
                        Totaltimeminu = Totaltimeminu + Convert.ToDouble(spNew1[1]);
                        Double Hours = 0;
                        Hours = Convert.ToDouble(Time * 60);
                        GrdSummary[GrdSummary.Rows - 1, colscount + 1] = Convert.ToString(Hours + Time1);


                        GrdSummary[GrdSummary.Rows - 1, colscount + 2] = 9 * DaysCount * 60;

                        if (dt3.Rows.Count > 0)
                        {
                            var Results1 = from row in dt3.AsEnumerable()
                                           where ((row.Field<string>("MachineCode") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1])))
                                           select row;

                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdSummary[GrdSummary.Rows - 1, colscount + 3] = Found1.Rows[0]["ServiceCount"];
                            }
                            else
                            {
                                GrdSummary[GrdSummary.Rows - 1, colscount + 3] = 0;
                            }
                        }
                        else
                        {
                            GrdSummary[GrdSummary.Rows - 1, colscount + 3] = 0;
                        }
                        Double avaimIn = 0, Totaldowntime = 0;
                        avaimIn = 9 * DaysCount * 60;
                        Totaldowntime = Convert.ToDouble(Hours + Time1);
                        if (Convert.ToString(GrdSummary[GrdSummary.Rows - 1, colscount + 3]) == "0")
                        {
                            GrdSummary[GrdSummary.Rows - 1, colscount + 4] = 0;
                        }
                        else
                        {
                            GrdSummary[GrdSummary.Rows - 1, colscount + 4] = (avaimIn - Totaldowntime) / Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, colscount + 3]);
                        }
                        if (Convert.ToString(GrdSummary[GrdSummary.Rows - 1, colscount + 3]) == "0")
                        {
                            GrdSummary[GrdSummary.Rows - 1, colscount + 5] = 0;
                        }
                        else
                        {
                            GrdSummary[GrdSummary.Rows - 1, colscount + 5] = (Totaldowntime) / Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, colscount + 3]);
                        }
                        GrdSummary[GrdSummary.Rows - 1, colscount + 6] = 9 * DaysCount;
                        GrdSummary[GrdSummary.Rows - 1, colscount + 7] = Math.Round(((9 * DaysCount) - (Time)) / ((9 * DaysCount) * 100), 5);
                    }
                    GrdSummary.Rows = GrdSummary.Rows + 5;
                    //int colscountNEW = GrdSummary.Cols;
                    //GrdSummary.Cols = GrdSummary.Cols + 1;
                    GrdSummary[GrdSummary.Rows - 4, 2] = "Break down hours";
                    GrdSummary[GrdSummary.Rows - 3, 2] = "Available Hrs";
                    GrdSummary[GrdSummary.Rows - 2, 2] = "Plat Up Time";
                    GrdSummary[GrdSummary.Rows - 1, 2] = "Plant Load  factor";
                   
                    for (int k = 3; k < colscount; k++)
                    {
                        Double Timenew = 0, Timenew1 = 0;
                        for (int j = 3; j < GrdSummary.Rows - 4; j++)
                        {
                            var Results1 = from row in dt1.AsEnumerable()
                                           where ((row.Field<string>("MachineCode") == Convert.ToString(GrdSummary[j, 1])) &&
                                           (row.Field<DateTime>("EntryDate") == Convert.ToDateTime(GrdSummary[1, k])))
                                           select row;

                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                // GrdSummary[GrdSummary.Rows - 1, k] = Found1.Rows[0]["ServiceHours"];
                                string sp = Convert.ToString(Found1.Rows[0]["ServiceHours"]);
                                string[] sps;
                                sps = sp.Split(":".ToCharArray());
                                Timenew = Timenew + Convert.ToDouble(sps[0]);
                                Timenew1 = Timenew1 + Convert.ToDouble(sps[1]);
                                //Count = Count + 1;
                            }
                        }
                        GrdSummary[GrdSummary.Rows - 4, k] = Convert.ToString(Timenew) + ":" + Convert.ToString(Timenew1);
                        GrdSummary[GrdSummary.Rows - 3, k] = MachineCount1 * 9;
                        GrdSummary[GrdSummary.Rows - 2, k] = Math.Round(Convert.ToDouble((((MachineCount1 * 9) - (Timenew + Timenew1)) / (MachineCount1 * 9)) * 100), 3);
                        GrdSummary[GrdSummary.Rows - 1, k] = Math.Round(Convert.ToDouble((((MachineCount1 * 9) - (Timenew + Timenew1)) / (MachineCount1 * 9)) * 100), 0) + "%";
                    }
                    GrdSummary[GrdSummary.Rows - 4, colscount] = Convert.ToString(TotalDowntime) + ":" + Convert.ToString(Totaltimeminu);
                    GrdSummary[GrdSummary.Rows - 3, colscount] = MachineCount1*9;
                    GrdSummary[GrdSummary.Rows - 2, colscount] = Math.Round(Convert.ToDouble((((MachineCount1 * 9) - (TotalDowntime + Totaltimeminu)) / (MachineCount1 * 9)) * 100), 3);
                    GrdSummary[GrdSummary.Rows - 1, colscount] = Math.Round(Convert.ToDouble((((MachineCount1 * 9) - (TotalDowntime + Totaltimeminu)) / (MachineCount1 * 9)) * 100), 0) + "%";
                }
            }
            else
            {
                MessageBox.Show("Please Select The month", CompanyName);
                return;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void ChkCategoryAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCategoryAll.Checked == true)
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, false);
                }
            }
        }

        private void FrmRejectionReasonMonth_Load(object sender, EventArgs e)
        {
            txtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            //Cmbmonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);
            //CategoryList();
            //ChkCategoryAll.Checked = true;
            //CmbRType.SelectedIndex = -1;
            //CmbRType.SelectedIndex = 0;
        }
        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "OpearationQuality", DtTmp, DtTmp1, dt);
            if (dt45.Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Rows[i]["OperationName"].ToString());
                }
            }
        }

        private void ChktypeAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChktypeAll.Checked == true)
            {
                for (int i = 0; i < ChkListType.Items.Count; i++)
                {
                    ChkListType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListType.Items.Count; i++)
                {
                    ChkListType.SetItemChecked(i, false);
                }
            }
           
        }

        private void CmbRType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRType.Text == "Month Wise")
            {
                label13.Visible = false;
                label14.Visible = false;
                txtFromDate.Visible = false;
                TxtToDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                TxtYear.Visible = true;
                label1.Visible = true;
                Cmbmonth.Visible = true;
                label2.Visible = true;
                
            }
            else
            {
                label13.Visible = true;
                label14.Visible = true;
                txtFromDate.Visible = true;
                TxtToDate.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                TxtYear.Visible = false;
                label1.Visible = false;
                Cmbmonth.Visible = false;
                label2.Visible = false;
            }

        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {

                if (txtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(txtFromDate.Text), "To Date") == false)
                        {
                            txtFromDate.Text = "";
                            txtFromDate.Focus();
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
                txtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (TxtToDate.Text != "")
                {
                    if (txtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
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
                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            txtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            Cmbmonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);
            CategoryList();
            ChkCategoryAll.Checked = true;
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
            GrdSummary.Rows = 0;
            GrdSummary.Rows = 1;
            for (int i = 0; i < ChkListCategory.Items.Count; i++)
            {
                ChkListCategory.SetItemChecked(i, false);
            }
            for (int i = 0; i < ChkListType.Items.Count; i++)
            {
                ChkListType.SetItemChecked(i, false);
            }
        }

        private void ChkRejAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRejAll.Checked == true)
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, false);
                }
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void Cmbmonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            DateTime Dt = DateTime.Now;
            int Year = Convert.ToInt16(TxtYear.Text.ToString());
            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
            txtFromDate.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
            TxtToDate.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
        }

        private string checkdate()
        {

            string sMonth = Cmbmonth.Text;
            string MonthNo = "";
            switch (sMonth)
            {
                case "Jan":
                    MonthNo = "01";
                    break;
                case "Feb":
                    MonthNo = "02";
                    break;
                case "Mar":
                    MonthNo = "03";
                    break;
                case "Apr":
                    MonthNo = "04";
                    break;
                case "May":
                    MonthNo = "05";
                    break;
                case "Jun":
                    MonthNo = "06";
                    break;
                case "Jul":
                    MonthNo = "07";
                    break;
                case "Aug":
                    MonthNo = "08";
                    break;
                case "Sep":
                    MonthNo = "09";
                    break;
                case "Oct":
                    MonthNo = "10";
                    break;
                case "Nov":
                    MonthNo = "11";
                    break;
                case "Dec":
                    MonthNo = "12";
                    break;
            }
            return MonthNo;

        }

        private void Cmbmonth_KeyDown(object sender, KeyEventArgs e)
        {
            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }
        }

        private void Cmbmonth_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;
        }


    }
}
