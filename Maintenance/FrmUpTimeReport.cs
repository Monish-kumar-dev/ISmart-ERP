using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmUpTimeReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataAdapter ada;
        String Path1;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        int IncNo = 0;
        int IncNo1 = 0;
        string startdt, enddt;
        public FrmUpTimeReport()
        {
            InitializeComponent();
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
            
                case "Item":
                    if (txtfromdt.Text != "" && txttodt.Text != "")
                    {
                        SW.SWComSearch("MaintenanceMasterCallsearch", "ITEMMASTERMaintain", "Item", TxtLocCode.Text, Convert.ToDateTime(txtfromdt.Text).ToString("yyyy/MM/dd"), Convert.ToDateTime(txttodt.Text).ToString("yyyy/MM/dd"), "", "", "", "", "", "");
                    }
                     break;
                case "Location":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "LOCATIONMAINTAIN", "Location", "", "", "", "", "", "", "", "", "");
                    break;
               
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                //case "MainType":

                //    TxtSMainCode.Text = FrmViewNew.listvar;

                //    break;
                //case "SameItem":
                //    txtitemcode.Text = FrmViewNew.listvar;
                //    txtitemname.Text = FrmViewNew.ListSubVar;

                //    break;
                case "Item":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    txtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_Itemhd", "ItemCode", FrmViewNew.listvar);
                    break;
                case "Location":
                   TxtLocCode .Text = FrmViewNew.listvar;
                   TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", FrmViewNew.listvar);
                    break;


            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (txtfromdt .Text !="" && txttodt .Text != "")
            {
                  DataTable dt = new DataTable();
                  DataTable dt1 = new DataTable();
                  DataTable dt2 = new DataTable();
            int count = CountSundays(Convert.ToDateTime ( txtfromdt.Text),Convert.ToDateTime( txttodt.Text));
            string sundaycount = "";
            string startdt, enddt;
            startdt = Convert.ToDateTime(txtfromdt.Text).ToString("yyyy/MM/dd");
            enddt = Convert.ToDateTime(txttodt.Text).ToString("yyyy/MM/dd");
            dt = BL.MaintainBreakdownAvail("Datecalc", startdt, enddt);
            dt1 = BL.MaintainBreakdownAvail("nonworkingsat", startdt, enddt);
            dt2 = BL.MaintainBreakdownAvail("GeneralLeave", startdt, enddt);
            int noofdays = int.Parse ( dt.Rows[0]["DiffDate"].ToString()) + 1;
            int nonworkingsat = int.Parse(dt1.Rows[0]["Nonworkingsat"].ToString());
            int generalleave = int.Parse(dt2.Rows[0]["GeneralLeave"].ToString());
            sundaycount = count.ToString();
            int totleave = nonworkingsat + generalleave + count;
            int totdays = noofdays - totleave;
            txtworkingdays.Text = totdays.ToString();
            }
            else 
            {
                MessageBox .Show ("Fromdate and Todate is Must");
            }

        }
        private int CountSundays(DateTime startDate, DateTime endDate)
        {
            int CountSunday = 0;

            for (DateTime dt = startDate; dt < endDate; dt = dt.AddDays(1.0))
            {
                if (dt.DayOfWeek == DayOfWeek.Sunday )
                {
                    CountSunday++;
                }
            }

            return CountSunday;
        }

        private void dtfrom_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtfromdt .Text != "")
                {
                    if (txttodt .Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txttodt.Text), Convert.ToDateTime(txtfromdt.Text), "To Date") == false)
                        {
                            txtfromdt.Text = "";
                            txtfromdt.Focus();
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

        private void dtfrom_ValueChanged(object sender, EventArgs e)
        {
            txtfromdt.Text = Convert.ToDateTime(dtfrom.Text).ToString("dd/MM/yyyy");
        }

        private void dtTo_ValueChanged(object sender, EventArgs e)
        {
            txttodt .Text = Convert.ToDateTime(dtTo.Text).ToString("dd/MM/yyyy");
        }

        private void dtTo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txttodt .Text != "")
                {
                    if (txtfromdt.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtfromdt.Text), Convert.ToDateTime(txttodt.Text), "From Date") == false)
                        {
                            txttodt.Text = "";
                            txttodt.Focus();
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
           
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (txtfromdt.Text != "" && txttodt.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UpTime");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Selection From Date and To Date is must ");
                }
                

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        public void timecalc()
        {
            if (txtfromdt.Text != "" && txttodt.Text != "")
            {
                DataTable dt = new DataTable();
                DataTable dt1 = new DataTable();
                DataTable dt2 = new DataTable();
                int count = CountSundays(Convert.ToDateTime(txtfromdt.Text), Convert.ToDateTime(txttodt.Text));
                string sundaycount = "";
                string startdt, enddt;
                startdt = Convert.ToDateTime(txtfromdt.Text).ToString("yyyy/MM/dd");
                enddt = Convert.ToDateTime(txttodt.Text).ToString("yyyy/MM/dd");
                dt = BL.MaintainBreakdownAvail("Datecalc", startdt, enddt);
                dt1 = BL.MaintainBreakdownAvail("nonworkingsat", startdt, enddt);
                dt2 = BL.MaintainBreakdownAvail("GeneralLeave", startdt, enddt);
                int noofdays = int.Parse(dt.Rows[0]["DiffDate"].ToString()) + 1;
                int nonworkingsat = int.Parse(dt1.Rows[0]["Nonworkingsat"].ToString());
                int generalleave = int.Parse(dt2.Rows[0]["GeneralLeave"].ToString());
                sundaycount = count.ToString();
                int totleave = nonworkingsat + generalleave + count;
                int totdays = noofdays - totleave;
                txtworkingdays.Text = totdays.ToString();
                //MaintainAvailibilityHrs
            }
         
        }

        private void txttodt_Leave(object sender, EventArgs e)
        {
           // timecalc();
            
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (txtfromdt.Text != "" && txttodt.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UpTime");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Selection From Date and To Date is must ");
                    }

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            //}
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (txtfromdt.Text != "" && txttodt.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UpTime");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Selection From Date and To Date is must ");
                    }
                  
                }
            //}
        }

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            //timecalc();

            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable dt3 = new DataTable();
            C1.Win.C1FlexGrid.CellStyle cc = this.FlxGrdMacMainSch.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.FlxGrdMacMainSch.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.FlxGrdMacMainSch.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle C5 = this.FlxGrdMacMainSch.Styles.Add("Col");
            C5.ForeColor = Color.Red;

            C1.Win.C1FlexGrid.CellStyle C51 = this.FlxGrdMacMainSch.Styles.Add("Col66");
            C51.TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdMacMainSch.AllowMerging = AllowMergingEnum.Free;
            C5.Font = new Font("Arial", 11, FontStyle.Bold);
            FlxGrdMacMainSch.Rows.Count = 2;
            FlxGrdMacMainSch.Rows.Fixed = 2;
            FlxGrdMacMainSch.Cols.Count = 7;
            FlxGrdMacMainSch.Rows[0].AllowMerging = true;
            FlxGrdMacMainSch.Cols[0].AllowEditing = false;
            FlxGrdMacMainSch.Cols[1].AllowEditing = false;
            FlxGrdMacMainSch.Cols[2].AllowEditing = false;
            FlxGrdMacMainSch.Cols[3].AllowEditing = false;
            FlxGrdMacMainSch.Cols[4].AllowEditing = false;
            FlxGrdMacMainSch.Cols[5].AllowEditing = false;
            FlxGrdMacMainSch.Cols[6].AllowEditing = false;

            int r = FlxGrdMacMainSch.Cols.Count;
           

                for (int i = 1; i < r; i++)
                {
                    FlxGrdMacMainSch[0, i] = "Up Time For Date  " + txtfromdt.Text + "  -   " + txttodt.Text;
                }
            

            FlxGrdMacMainSch[1, 0] = "SL No.";
            FlxGrdMacMainSch[1, 1] = "Item code";
            FlxGrdMacMainSch[1, 2] = "Item Name";
            FlxGrdMacMainSch[1, 3] = "CompanyRef No";
            FlxGrdMacMainSch[1, 4] = "Total Working Time";
            FlxGrdMacMainSch[1, 5] = "Total Breakdown Time";
            FlxGrdMacMainSch[1, 6] = "UpTime";


            // GridnonreturnableRpt[0, 14] = "DcType";
            FlxGrdMacMainSch.Cols[1].Width = 150;
            FlxGrdMacMainSch.Cols[2].Width = 150;
            FlxGrdMacMainSch.Cols[3].Width = 100;
            FlxGrdMacMainSch.Cols[4].Width = 100;
            FlxGrdMacMainSch.Cols[5].Width = 150;
            FlxGrdMacMainSch.Cols[6].Width = 100;


            FlxGrdMacMainSch.Cols[1].Style = cc;
            FlxGrdMacMainSch.Cols[2].Style = cc;
            FlxGrdMacMainSch.Cols[3].Style = cc;
            FlxGrdMacMainSch.Cols[4].Style = cc;
            FlxGrdMacMainSch.Cols[5].Style = cc;
            FlxGrdMacMainSch.Cols[6].Style = cc;

            if (txtfromdt.Text != "" && txttodt.Text != "")
            {
                startdt = Convert.ToDateTime(txtfromdt.Text).ToString("yyyy/MM/dd");
                enddt = Convert.ToDateTime(txttodt.Text).ToString("yyyy/MM/dd");
            }
            else
            {
                MessageBox.Show("From and To Date is must");
            }
            //lbltext.Text = "MTTR For Date  " + txtfromdt.Text + "  -   " + txttodt.Text;



            dt = BL.Uptime("Fill", startdt, enddt, TxtItemCode.Text);
            Double MTBF = 0.00, downtime = 0.00,Icount=0.00;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdMacMainSch.Rows.Add();
                    FlxGrdMacMainSch[i + 2, 0] = i + 1;
                    FlxGrdMacMainSch[i + 2, 1] = dt.Rows[i]["ItemCode"].ToString();
                    FlxGrdMacMainSch[i + 2, 2] = dt.Rows[i]["ItemName"].ToString();
                    FlxGrdMacMainSch[i + 2, 3] = dt.Rows[i]["CompanyReferenceNo"].ToString();
                    FlxGrdMacMainSch[i + 2, 4] = dt.Rows[i]["tin"].ToString();
                    FlxGrdMacMainSch[i + 2, 5] = dt.Rows[i]["icount"].ToString();
                    FlxGrdMacMainSch[i + 2, 6] = dt.Rows[i]["MtBF"].ToString();
                    downtime=downtime+Convert.ToDouble(FlxGrdMacMainSch[i + 2, 4]);
                    Icount=Icount+Convert.ToDouble(FlxGrdMacMainSch[i + 2, 5]);
                    MTBF = MTBF + Convert.ToDouble(FlxGrdMacMainSch[i + 2, 6]);
                }
                FlxGrdMacMainSch.Rows.Add();
                FlxGrdMacMainSch[FlxGrdMacMainSch.Rows.Count - 1, 3] = "TOTAL";
                FlxGrdMacMainSch[FlxGrdMacMainSch.Rows.Count - 1, 4] = downtime.ToString("0.00");
                FlxGrdMacMainSch[FlxGrdMacMainSch.Rows.Count - 1, 5] = Icount.ToString("0.00");
                FlxGrdMacMainSch[FlxGrdMacMainSch.Rows.Count - 1, 6] = (((downtime - Icount) / downtime)*100).ToString("0.00");
            }
            FlxGrdMacMainSch.AutoSizeCols();
            FlxGrdMacMainSch.Rows[0].AllowMerging = true;
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            txtfromdt.Clear();
            txttodt.Clear();
            TxtItemCode.Clear();
            txtItemName.Clear();
            txtworkingdays.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            FlxGrdMacMainSch.Rows .Count =2;
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {

            PrintDocument pd = FlxGrdMacMainSch.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            // Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            FlxGrdMacMainSch.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxGrdMacMainSch.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void txtworkingdays_TextChanged(object sender, EventArgs e)
        {
           // timecalc();
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UpTime");
                    FrmV.ShowDialog(this);
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UpTime");
                FrmV.ShowDialog(this);

            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UpTime");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtfromdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txtfromdt);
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
                MessageBox.Show(ex.Message.ToString());
            }




        }

        private void txttodt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txttodt);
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
                MessageBox.Show(ex.Message.ToString());
            }




        }

       
    }
}
