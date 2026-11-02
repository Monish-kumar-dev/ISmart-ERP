using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmAttendancePunchReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmAttendancePunchReport()
        {
            InitializeComponent();
        }

        private void FrmAttendancePunchReport_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("HR", "Attendance Punch Report Transfer");
            CmbType.Text = "Date";
            LblMonth.Visible = false;
            LblFromDate.Visible = false;
            LblToDate.Visible = false;
            CmbMonth.Visible = false;
            DTP2.Visible = false;
            DTP3.Visible = false;
            
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(CmbType.Text == "Date")
            {
                LblMonth.Visible = false;
                LblFromDate.Visible = false;
                LblToDate.Visible = false;
                CmbMonth.Visible = false;
                DTP2.Visible = false;
                DTP3.Visible = false;
                LblDate.Visible = true;
                DTP1.Visible = true;
                TxtDate.Visible = true;
            }
            else if (CmbType.Text == "Month")
            {
                LblMonth.Visible = true;
                LblFromDate.Visible = true;
                LblToDate.Visible = true;
                CmbMonth.Visible = true;
                DTP2.Visible = true;
                DTP3.Visible = true;
                LblDate.Visible = false;
                DTP1.Visible = false;
                TxtDate.Visible = false;
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                DTP3.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void BtnTransfer_Click(object sender, EventArgs e)
        //{
        //    DataTable dt = new DataTable();
        //    if(CmbType.Text == "Date")
        //    {
        //        dt = BL.AttendancePunchReport(CmbType.Text, TxtDate.Text, "", "", "", "Date");
        //    }
        //    else
        //    {
        //        dt = BL.AttendancePunchReport(CmbType.Text,"",CmbMonth.Text,DTP2.Text,DTP3.Text, "Month");
        //    }
        //    MessageBox.Show("Transfered Successfully");
        //}

        private void BtnTransfer_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            if (CmbType.Text == "Date")
            {
                // TxtDate.Text = Convert.ToDateTime(TxtDate.Text).ToString("yyyy-MM-dd");


                //dt = BL.AttendancePunchReport(CmbType.Text, Convert.ToDateTime(TxtDate.Text).ToString("yyyy-MM-dd"), "", "", "", "Date");

                dt = BL.AttendancePunchReport(CmbType.Text, Convert.ToDateTime(TxtDate.Text).ToString(), "", "", "", "Date");
            }
            else
            {

                //DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("yyyy-MM-dd");

                //DTP3.Text = Convert.ToDateTime(DTP3.Text).ToString("yyyy-MM-dd");


                dt = BL.AttendancePunchReport(CmbType.Text, "", CmbMonth.Text, Convert.ToDateTime(DTP2.Text).ToString("yyyy-MM-dd"), Convert.ToDateTime(DTP3.Text).ToString("yyyy-MM-dd"), "Month");
            }
            MessageBox.Show("Transfered Successfully");
        }

        
        private void Month()
        {
            if (CmbMonth.Text == "April")
            {
                DTP2.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("30/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "May")
            {
                DTP2.Value = Convert.ToDateTime("01/05/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("31/05/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "June")
            {
                DTP2.Value = Convert.ToDateTime("01/06/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("30/06/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "July")
            {
                DTP2.Value = Convert.ToDateTime("01/07/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("31/07/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "August")
            {
                DTP2.Value = Convert.ToDateTime("01/08/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("31/08/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "September")
            {
                DTP2.Value = Convert.ToDateTime("01/09/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("31/09/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "October")
            {
                DTP2.Value = Convert.ToDateTime("01/10/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("31/10/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "November")
            {
                DTP2.Value = Convert.ToDateTime("01/11/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("30/11/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "December")
            {
                DTP2.Value = Convert.ToDateTime("01/12/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                DTP3.Value = Convert.ToDateTime("31/12/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            if (CmbMonth.Text == "January")
            {
                DTP2.Value = Convert.ToDateTime("01/01/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
                DTP3.Value = Convert.ToDateTime("31/01/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
            }
            if (CmbMonth.Text == "February")
            {
                String Month = SW.AccountYear().ToString().Substring(5, 4);
                double mon = Convert.ToDouble(Month) % 4;
                if (mon == 0)
                {
                    DTP2.Value = Convert.ToDateTime("01/02/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
                    DTP3.Value = Convert.ToDateTime("29/02/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
                }
                else
                {
                    DTP2.Value = Convert.ToDateTime("01/02/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
                    DTP3.Value = Convert.ToDateTime("28/02/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
                }
            }
            if (CmbMonth.Text == "March")
            {
                DTP2.Value = Convert.ToDateTime("01/03/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
                DTP3.Value = Convert.ToDateTime("31/03/" + Convert.ToString(SW.AccountYear().ToString().Substring(5, 4)));
            }
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            Month();
        }
    }
}
