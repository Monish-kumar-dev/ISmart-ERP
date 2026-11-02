using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Collections;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using Microsoft.VisualBasic;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmRptView : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String _strRptName;
        String _strFormula;
        String _strOption;
        String strFromdt;
        String strToDt;
        int intOptbetDate;
        string   RptTitle ;

        private ReportDocument RptOut;
        private int WM_QUERYENDSESSION = 0x11;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                SqlConnection con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                SqlDataReader TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        public FrmRptView(String strReptName, String strFormulas, String strOptions, String straFromdt, String straToDt, int intaOptbetDate, String TitleName)
        {
            Load += FrmRptView_Load;
            InitializeComponent();
            _strRptName = strReptName;
            _strFormula = strFormulas;
            _strOption = strOptions;
            RptTitle = TitleName;
            if (straFromdt != "" && straToDt != "")
            {
                strFromdt = Convert.ToDateTime(straFromdt).ToString("dd/MM/yyyy");
                strToDt = Convert.ToDateTime(straToDt).ToString("dd/MM/yyyy");
            }
            else
            {
                strFromdt = straFromdt;
                strToDt = straToDt;
            }
           
            intOptbetDate = intaOptbetDate;
        }

        private void LoadRpt()
        {
            if (_strOption.ToUpper() == "ALL")
            {
                ConfigureCrystalReports(_strRptName);
                RptOut.Refresh();
                CryRtpViewer.ReportSource = RptOut;
                if (_strFormula != "")
                {
                    CryRtpViewer.SelectionFormula = _strFormula;
                }
            }
            else
            {
                ConfigureCrystalReports(_strRptName);
                RptOut.Refresh();
                CryRtpViewer.ReportSource = RptOut;
                CryRtpViewer.SelectionFormula = _strFormula;
            }
        }

        private void ConfigureCrystalReports(String repPath)
        {
            SW.Readinifile();
            RptOut = new ReportDocument();
            
            //String reportPath = String.Format("{0}\\" + repPath, Path.GetDirectoryName(Application.ExecutablePath));

            string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
           // string PathNew = Path1.Replace("\\\\", "\\");
            String reportPath = String.Format("{0}" + repPath, PathNew);
            RptOut.Load(reportPath);    
           
            //RptOut.Database.Tables.SetDataSource=
            for (int i = 0; i < RptOut.DataDefinition.FormulaFields.Count; i++)
            {
                if (RptOut.DataDefinition.FormulaFields[i].FormulaName == "{@CompanyName}")
                {
                    // RptOut.DataDefinition.FormulaFields[i].Text = "'" + SW.strCompanyName + "' ";
                    RptOut.DataDefinition.FormulaFields[i].Text = "'" + MdlAuto.CompanyName + "' ";
                    
                }
                else if (RptOut.DataDefinition.FormulaFields[i].FormulaName == "{@Address1}")
                {
                     RptOut.DataDefinition.FormulaFields[i].Text = "'" + SW.ini_address1 + "' ";
                }
                else if (RptOut.DataDefinition.FormulaFields[i].FormulaName == "{@Address2}")
                {
                     RptOut.DataDefinition.FormulaFields[i].Text = "'" + SW.ini_address2 + "' ";
                }

                else if (RptOut.DataDefinition.FormulaFields[i].FormulaName == "{@Title}")
                {
                    RptOut.DataDefinition.FormulaFields[i].Text = "'" + RptTitle + "' ";
                }

                else if (RptOut.DataDefinition.FormulaFields[i].FormulaName == "{@UNAPPROVEDVENDOR}")
                {
                    RptOut.DataDefinition.FormulaFields[i].Text = "'" + MdlAuto.UNAPPROVEDVENDOR + "' ";
                }
                
                if (Convert.ToInt16(intOptbetDate) == 1)
                {
                    if (RptOut.DataDefinition.FormulaFields[i].FormulaName == "{@FromDate}")
                    {
                        RptOut.DataDefinition.FormulaFields[i].Text = "'" + strFromdt + "'";
                    }
                    if (RptOut.DataDefinition.FormulaFields[i].FormulaName == "{@ToDate}")
                    {
                        RptOut.DataDefinition.FormulaFields[i].Text = "'" + strToDt + "'";
                    }
                    //RptOut.DataDefinition.FormulaFields[3].Text = "'" + strFromdt + "'";
                    //RptOut.DataDefinition.FormulaFields[4].Text = "'" + strToDt + "'";
                }
            }
           

           // RptOut.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";
           // RptOut.DataDefinition.FormulaFields[1].Text = "'" + SW.ini_address1 + "' ";
           // RptOut.DataDefinition.FormulaFields[2].Text = "'" + SW.ini_address2 + "' ";
            //RptOut.DataDefinition.FormulaFields[0].   
            //if (Convert.ToInt16(intOptbetDate) == 1)
            //{
            //    RptOut.DataDefinition.FormulaFields[3].Text = "'" + strFromdt + "'";
            //    RptOut.DataDefinition.FormulaFields[4].Text = "'" + strToDt + "'";
            //}
                      
                        
            if (MdlAuto.boolvar == false)
            {
                RptOut.DataDefinition.FormulaFields[1].Text = "'" + MdlAuto.StrRptStatus + " by " + MdlAuto.StrRptAppStage + "'";
            }
           
            
            ConnectionInfo connectionInfo = new ConnectionInfo();
            connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
            connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
            connectionInfo.UserID = SW.ini_USERID.Trim();
            connectionInfo.Password = SW.ini_PASSWORD.Trim();
            SetDBLogonForReport(connectionInfo, RptOut);
        }

        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
                table.Location = tableLogonInfo.ConnectionInfo.DatabaseName + ".dbo." +
                             table.Location.Substring(table.Location.LastIndexOf(".") + 1);
            }
        }

        private void FrmRptView_Load(object sender, EventArgs e)
        {
            try
            {
                //this.CryRtpViewer.RefreshReport();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CryRtpViewer_Load(object sender, EventArgs e)
        {
            try
            {
                LoadRpt();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRptView_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRptView_FormClosing(object sender, FormClosingEventArgs e)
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
        }
    }
}
