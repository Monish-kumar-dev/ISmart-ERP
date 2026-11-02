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
    public partial class FrmScheduleCalendar : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmScheduleCalendar()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {

            Process(label1.Text, label2.Text);
        }
    private void Process(String Month="",String Year="")
        {
            string month = Month;// should be in the format of Jan, Feb, Mar, Apr, etc...
            int yearofMonth = Convert.ToInt32(Year);
            DateTime dateTime = Convert.ToDateTime("01-" + month + "-" + yearofMonth);
            DataRow dr;
            DataTable dt = new DataTable();
            dt.Columns.Add("Mon");
            dt.Columns.Add("Tue");
            dt.Columns.Add("Wed");
            dt.Columns.Add("Thu");
            dt.Columns.Add("Fri");
            dt.Columns.Add("Sat");
            dt.Columns.Add("Sun");
            dr = dt.NewRow();
            for (int i = 0; i < DateTime.DaysInMonth(dateTime.Year, dateTime.Month); i += 1)
            {
                //txtMonth.Text = Convert.ToDateTime(dateTime.AddDays(0)).ToString("dddd");
                if (Convert.ToDateTime(dateTime.AddDays(i)).ToString("dddd") == "Monday")
                {
                    dr["Mon"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Tuesday")
                {
                    dr["Tue"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Wednesday")
                {
                    dr["Wed"] = i + 1;

                }
                if (dateTime.AddDays(i).ToString("dddd") == "Thursday")
                {
                    dr["Thu"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Friday")
                {
                    dr["Fri"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Saturday")
                {
                    dr["Sat"] = i + 1;
                }
                if (dateTime.AddDays(i).ToString("dddd") == "Sunday")
                {
                    dr["Sun"] = i + 1;
                    dt.Rows.Add(dr);
                    dr = dt.NewRow();
                    continue;
                }
                if (i == DateTime.DaysInMonth(dateTime.Year, dateTime.Month) - 1)
                {
                    dt.Rows.Add(dr);
                    dr = dt.NewRow();

                }

            }

            GridView1.DataSource = dt;
            GridView1.Cols[0].Visible = false;
            for (int i = 0; i < GridView1.Rows.Count; i++)
            {
                GridView1.Rows[i].Height = 25;
            }
            for (int i = 0; i < GridView1.Cols.Count; i++)
            {
                GridView1.Cols[i].Width = 35;
            }
           
            
            DataTable dtplan = new DataTable();
            dtplan = BL.SelectScheduleCalendar("PlanProgram", label1.Text, label2.Text,"");
            C1.Win.C1FlexGrid.CellStyle cs = this.GridView1.Styles.Add("myStyle");
            cs.BackColor = Color.Green;
            if (dtplan.Rows.Count > 0)
            {
                for (int m = 1; m < GridView1.Cols.Count; m++)
                {
                    for (int k = 1; k < GridView1.Rows.Count; k++)
                    {
                        var Results = from Row in dtplan.AsEnumerable()
                                      where Row.Field<string>("Dayno") == Convert.ToString(GridView1[k, m])

                                      select Row;
                        DataTable Found1 = new DataTable();
                        if (Results.Any())
                        {
                            Found1 = Results.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            this.GridView1.SetCellStyle(k, m, cs);
                        }
                    }
                }
            }



        }

        private void FrmScheduleCalendar_Load(object sender, EventArgs e)
        {
            label1.Text = String.Format("{0:MMMM}", DateTime.Now);
            label2.Text = String.Format("{0:yyyy}", DateTime.Now);
            Process(label1.Text, label2.Text);
            MdlAuto.year = label2.Text;
            MdlAuto.Month = label1.Text;
        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectScheduleCalendar("PMonthYear", label1.Text, label2.Text,"");
            if (dt.Rows.Count > 0)
            {
                label1.Text = Convert.ToString(dt.Rows[0]["MonthNames"]);
            }
            label2.Text = label2.Text;
            if (dt.Rows.Count == 0)
            {
                label1.Text = "December";
                label2.Text = Convert.ToString(Convert.ToDouble(label2.Text) - 1);
            }
            MdlAuto.year = label2.Text;
            MdlAuto.Month = label1.Text;
            Process(label1.Text, label2.Text);
            //label1.Text = DateTime.Now.AddMonths(-1).ToString("MMMM") + ' ' + String.Format("{0:yyyy}", DateTime.Now);
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectScheduleCalendar("LMonthYear", label1.Text, label2.Text,"");
            if (dt.Rows.Count > 0)
            {
                label1.Text = Convert.ToString(dt.Rows[0]["MonthNames"]);
            }
            label2.Text = label2.Text;
            if (dt.Rows.Count == 0)
            {
                label1.Text = "January";
                label2.Text = Convert.ToString(Convert.ToDouble(label2.Text) + 1);
            }
            MdlAuto.year = label2.Text;
            MdlAuto.Month = label1.Text;
            Process(label1.Text, label2.Text);
        }

        private void GridView1_MouseHover(object sender, EventArgs e)
        {
         
        }

        private void GridView1_MouseMove(object sender, MouseEventArgs e)
        {
           
        }

        private void GridView1_MouseCaptureChanged(object sender, EventArgs e)
        {
            //int selectedrow = GridView1.Row;
            //int selectedcol = GridView1.Col;
            //DataTable dtplan = new DataTable();
            //dtplan = BL.SelectScheduleCalendar("PlanProgramDetails", label1.Text, label2.Text, Convert.ToString(GridView1[selectedrow, selectedcol]));
            //if (dtplan.Rows.Count > 0)
            //{
            //    toolTip1.Show(Convert.ToString(dtplan.Rows[0]["Program"]), GridView1);
            //}
            //else
            //{
            //    toolTip1.Hide(GridView1);
            //}
        }

        private void toolTip1_Draw(object sender, DrawToolTipEventArgs e)
        {

        }

        private void GridView1_MouseClick(object sender, MouseEventArgs e)
        {
            int selectedrow = GridView1.Row;
            int selectedcol = GridView1.Col;
            DataTable dtplan = new DataTable();
            dtplan = BL.SelectScheduleCalendar("PlanProgramDetails", label1.Text, label2.Text, Convert.ToString(GridView1[selectedrow, selectedcol]));
            FrmActualPrograms AP = new FrmActualPrograms(dtplan);
            if (dtplan.Rows.Count > 0)
            {
                AP.WindowState = FormWindowState.Normal;
                AP.StartPosition = FormStartPosition.CenterParent;
                AP.Show();
                AP.BringToFront();
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }
    }
}
