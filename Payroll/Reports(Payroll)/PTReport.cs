using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class PTReport : Form
    {
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer bl = new Blayer();
        DataTable dt = new DataTable();
        public PTReport()
        {
            InitializeComponent();
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int WM_QUERYENDSESSION = 0x11;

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
            else if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        private void PTReport_Load(object sender, EventArgs e)
        {
            c1FlexGrid1[0, 0] = "SLNo";
            c1FlexGrid1.Rows.Count = 3;
            if (CmbQuarter.Text != "")
            {
                if (CmbQuarter.Text == "2nd Quarter")
                {
                    c1FlexGrid1[0, 1] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 2] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 3] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 4] = "Jan-'" + AccYear.Substring(7, 2) + "'";
                    c1FlexGrid1[0, 5] = "Feb-'" + AccYear.Substring(7, 2) + "'";
                    c1FlexGrid1[0, 6] = "Mar-'" + AccYear.Substring(7, 2) + "'";
                }
                else
                {
                    c1FlexGrid1[0, 1] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 2] = "May-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 3] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 4] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 5] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 6] = "Sep-'" + AccYear.Substring(2, 2) + "'";
                }
            }
        }

        private void CmbQuarter_TextChanged(object sender, EventArgs e)
        {
            c1FlexGrid1[0, 0] = "SLNo";
            c1FlexGrid1.Rows.Count = 3;
            c1FlexGrid1.Rows.Fixed = 1;
            c1FlexGrid1.Rows.Fixed = 2;
            if (CmbQuarter.Text != "")
            {
                c1FlexGrid1.Cols.Frozen = 2;
                c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                c1FlexGrid1.Rows[0].AllowMerging = true;
                c1FlexGrid1.Cols[1].AllowMerging = true;
                c1FlexGrid1.Cols[2].AllowMerging = true;
                c1FlexGrid1[0, 1] = "EmployeeCode";
                c1FlexGrid1[1, 1] = "EmployeeCode";
                c1FlexGrid1[0, 2] = "EmployeeName";
                c1FlexGrid1[1, 2] = "EmployeeName";
                c1FlexGrid1[0, 15] = "Total Gross";
                c1FlexGrid1[1, 15] = "Total Gross";
                c1FlexGrid1[0, 16] = "PT SLAB";
                c1FlexGrid1[1, 16] = "PT SLAB";
                c1FlexGrid1[0, 17] = "Detected PT";
                c1FlexGrid1[1, 17] = "Detected PT";
                c1FlexGrid1[0, 18] = "Pending PT";
                c1FlexGrid1[1, 18] = "Pending PT";

                CellStyle cs = c1FlexGrid1.Styles.Add("First");
                cs.Font = new Font(c1FlexGrid1.Font, FontStyle.Bold);
                c1FlexGrid1.Rows[0].Style = cs;
                c1FlexGrid1.Rows[1].Style = cs;

                c1FlexGrid1[1, 1] = "EmployeeCode";
                c1FlexGrid1[1, 2] = "EmployeeName";
                c1FlexGrid1[1, 3] = "Gross";
                c1FlexGrid1[1, 4] = "PT";
                c1FlexGrid1[1, 5] = "Gross";
                c1FlexGrid1[1, 6] = "PT";
                c1FlexGrid1[1, 7] = "Gross";
                c1FlexGrid1[1, 8] = "PT";
                c1FlexGrid1[1, 9] = "Gross";
                c1FlexGrid1[1, 10] = "PT";
                c1FlexGrid1[1, 11] = "Gross";
                c1FlexGrid1[1, 12] = "PT";
                c1FlexGrid1[1, 13] = "Gross";
                c1FlexGrid1[1, 14] = "PT";
                c1FlexGrid1[1, 15] = "Total Gross";
                c1FlexGrid1[1, 16] = "PT SLAB";
                c1FlexGrid1[1, 17] = "Detected PT";
                c1FlexGrid1[1, 18] = "Pending PT";
                if (CmbQuarter.Text == "2nd Quarter")
                {
                    c1FlexGrid1[0, 3] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 4] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 5] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 6] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 7] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 8] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 9] = "Jan-'" + AccYear.Substring(7, 2) + "'";
                    c1FlexGrid1[0, 10] = "Jan-'" + AccYear.Substring(7, 2) + "'";
                    c1FlexGrid1[0, 11] = "Feb-'" + AccYear.Substring(7, 2) + "'";
                    c1FlexGrid1[0, 12] = "Feb-'" + AccYear.Substring(7, 2) + "'";
                    c1FlexGrid1[0, 13] = "Mar-'" + AccYear.Substring(7, 2) + "'";
                    c1FlexGrid1[0, 14] = "Mar-'" + AccYear.Substring(7, 2) + "'";

                    dt = bl.SelectPT(MdlAuto.StrAccYear, "SecondQuarter", "", "", "");
                    //int j = 0;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 2; i <= dt.Rows.Count + 1; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[i, 1] = dt.Rows[i - 2]["EmployeeCode"].ToString();
                            c1FlexGrid1[i, 2] = dt.Rows[i - 2]["EmployeeName"].ToString();
                            //j++;
                        }
                    }
                    DataTable dtm = new DataTable();
                    dtm = bl.SelectPT("", "Month", "", "10", MdlAuto.StrAccYear.Substring(0, 4));
                    if (dtm.Rows.Count > 0)
                    {
                        DataTable dtOct = new DataTable();
                        for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                        {
                            dtOct = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "10", MdlAuto.StrAccYear.Substring(0, 4));
                            if (dtOct.Rows.Count > 0)
                            {
                                c1FlexGrid1[i, 3] = dtOct.Rows[0]["GrossAmount"].ToString();
                                c1FlexGrid1[i, 4] = dtOct.Rows[0]["ProfessionalTax"].ToString();
                            }
                            else
                            {
                                c1FlexGrid1[i, 3] = 0.00;
                                c1FlexGrid1[i, 4] = 0.00;
                            }
                        }

                        DataTable dtNov = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "11", MdlAuto.StrAccYear.Substring(0, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtNov = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "11", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dtNov.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 5] = dtNov.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 6] = dtNov.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 5] = 0.00;
                                    c1FlexGrid1[i, 6] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 5] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 7] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 9] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 5] = 0;
                                    c1FlexGrid1[i, 7] = 0;
                                    c1FlexGrid1[i, 9] = 0;
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;
                        }

                        DataTable dtDec = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "12", MdlAuto.StrAccYear.Substring(0, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtDec = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "12", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dtDec.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 7] = dtDec.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 8] = dtDec.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 7] = 0.00;
                                    c1FlexGrid1[i, 8] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 7] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 9] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 7] = 0;
                                    c1FlexGrid1[i, 9] = 0;
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;

                        }

                        DataTable dtJan = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "1", MdlAuto.StrAccYear.Substring(5, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtJan = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "1", MdlAuto.StrAccYear.Substring(5, 4));
                                if (dtJan.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 9] = dtJan.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 10] = dtJan.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 9] = 0.00;
                                    c1FlexGrid1[i, 10] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "",  MdlAuto.StrAccYear.Substring(5, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 9] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 9] = 0;
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;
                        }

                        DataTable dtFeb = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "2", MdlAuto.StrAccYear.Substring(5, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtFeb = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "2", MdlAuto.StrAccYear.Substring(5, 4));

                                if (dtFeb.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 11] = dtFeb.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 12] = dtFeb.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 11] = 0.00;
                                    c1FlexGrid1[i, 12] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "",  MdlAuto.StrAccYear.Substring(5, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;

                        }
                        DataTable dtMar = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "3", MdlAuto.StrAccYear.Substring(5, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtMar = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "3", MdlAuto.StrAccYear.Substring(5, 4));
                                if (dtMar.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 13] = dtMar.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 14] = dtMar.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 13] = 0.00;
                                    c1FlexGrid1[i, 14] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "", MdlAuto.StrAccYear.Substring(5, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;
                        }
                    }
                    else
                    {
                        for (int k = 2; k < c1FlexGrid1.Rows.Count-1; k++)
                        {
                            dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[k, 1]), "", "");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    c1FlexGrid1[k, 3] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 5] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 7] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 9] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                            }
                        }
                    }
                labe1:
                    for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                    {
                        c1FlexGrid1[i, 15] = (Convert.ToDouble(c1FlexGrid1[i, 3]) + Convert.ToDouble(c1FlexGrid1[i, 5]) +
                            Convert.ToDouble(c1FlexGrid1[i, 7]) + Convert.ToDouble(c1FlexGrid1[i, 9]) + Convert.ToDouble(c1FlexGrid1[i, 11]) +
                            Convert.ToDouble(c1FlexGrid1[i, 13])).ToString();

                        c1FlexGrid1[i, 17] = (Convert.ToDouble(c1FlexGrid1[i, 4]) + Convert.ToDouble(c1FlexGrid1[i, 6]) +
                         Convert.ToDouble(c1FlexGrid1[i, 8]) + Convert.ToDouble(c1FlexGrid1[i, 10]) + Convert.ToDouble(c1FlexGrid1[i, 12]) +
                         Convert.ToDouble(c1FlexGrid1[i, 14])).ToString();

                        DataTable DtElement = new DataTable();
                        DtElement = bl.SelectPT("", "ElementCondition", "", Convert.ToString(c1FlexGrid1[i, 15]), "");
                        if (DtElement.Rows.Count > 0)
                        {
                            c1FlexGrid1[i, 16] = DtElement.Rows[0]["Amount"].ToString();
                        }
                        c1FlexGrid1[i, 18] = Convert.ToInt32((c1FlexGrid1[i, 16])) - Convert.ToInt32((c1FlexGrid1[i, 17]));
                    }

                    for (int k = 3; k < c1FlexGrid1.Cols.Count; k++)
                    {
                        c1FlexGrid1.Subtotal(AggregateEnum.Sum, 2, -1, k, "Grand Total");
                    }
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                }
                else
                {
                    c1FlexGrid1[0, 3] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 4] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 5] = "May-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 6] = "May-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 7] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 8] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 9] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 10] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 11] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 12] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 13] = "Sep-'" + AccYear.Substring(2, 2) + "'";
                    c1FlexGrid1[0, 14] = "Sep-'" + AccYear.Substring(2, 2) + "'";

                    dt = bl.SelectPT(MdlAuto.StrAccYear, "FirstQuarter", "", "", "");
                    //int j = 0;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 2; i <= dt.Rows.Count + 1; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[i, 1] = dt.Rows[i - 2]["EmployeeCode"].ToString();
                            c1FlexGrid1[i, 2] = dt.Rows[i - 2]["EmployeeName"].ToString();
                            //j++;
                        }
                    }

                    DataTable dtApr = new DataTable();
                    DataTable dtm = new DataTable();
                    dtm = bl.SelectPT("", "Month", "", "4", MdlAuto.StrAccYear.Substring(0, 4));
                    if (dtm.Rows.Count > 0)
                    {
                        for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                        {
                            dtApr = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "4", MdlAuto.StrAccYear.Substring(0, 4));
                            if (dtApr.Rows.Count > 0)
                            {
                                c1FlexGrid1[i, 3] = dtApr.Rows[0]["GrossAmount"].ToString();
                                c1FlexGrid1[i, 4] = dtApr.Rows[0]["ProfessionalTax"].ToString();
                            }
                            else
                            {
                                c1FlexGrid1[i, 3] = 0.00;
                                c1FlexGrid1[i, 4] = 0.00;
                            }
                        }

                        DataTable dtMay = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "5", MdlAuto.StrAccYear.Substring(0, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtMay = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "5", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dtMay.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 5] = dtMay.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 6] = dtMay.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 5] = 0.00;
                                    c1FlexGrid1[i, 6] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    for (int j = 0; j < dt.Rows.Count; j++)
                                    {
                                        c1FlexGrid1[i, 5] = dt.Rows[0]["Amount"].ToString();
                                        c1FlexGrid1[i, 7] = dt.Rows[0]["Amount"].ToString();
                                        c1FlexGrid1[i, 9] = dt.Rows[0]["Amount"].ToString();
                                        c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                        c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                    }
                                }
                                else
                                {
                                    c1FlexGrid1[i, 5] = 0;
                                    c1FlexGrid1[i, 7] = 0;
                                    c1FlexGrid1[i, 9] = 0;
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                        }

                        DataTable dtJun = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "6", MdlAuto.StrAccYear.Substring(0, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtJun = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "6", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dtJun.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 7] = dtJun.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 8] = dtJun.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 7] = 0.00;
                                    c1FlexGrid1[i, 8] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "",  MdlAuto.StrAccYear.Substring(0, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    for (int j = 0; j < dt.Rows.Count; j++)
                                    {
                                        c1FlexGrid1[i, 7] = dt.Rows[0]["Amount"].ToString();
                                        c1FlexGrid1[i, 9] = dt.Rows[0]["Amount"].ToString();
                                        c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                        c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                    }
                                }
                                else
                                {
                                    c1FlexGrid1[i, 7] = 0;
                                    c1FlexGrid1[i, 9] = 0;
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;
                        }

                        DataTable dtJul = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "7", MdlAuto.StrAccYear.Substring(0, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtJul = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "7", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dtJul.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 9] = dtJul.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 10] = dtJul.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 9] = 0.00;
                                    c1FlexGrid1[i, 10] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 9] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 9] = 0;
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;
                        }

                        DataTable dtAug = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "8", MdlAuto.StrAccYear.Substring(0, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtAug = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "8", MdlAuto.StrAccYear.Substring(0, 4));

                                if (dtAug.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 11] = dtAug.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 12] = dtAug.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 11] = 0.00;
                                    c1FlexGrid1[i, 12] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 11] = 0;
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;
                        }

                        DataTable dtSep = new DataTable();
                        dtm = bl.SelectPT("", "Month", "", "9", MdlAuto.StrAccYear.Substring(0, 4));
                        if (dtm.Rows.Count > 0)
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dtSep = bl.SelectPT("", "Employee", Convert.ToString(c1FlexGrid1[i, 1]), "9", MdlAuto.StrAccYear.Substring(0, 4));

                                if (dtSep.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 13] = dtSep.Rows[0]["GrossAmount"].ToString();
                                    c1FlexGrid1[i, 14] = dtSep.Rows[0]["ProfessionalTax"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 13] = 0.00;
                                    c1FlexGrid1[i, 14] = 0.00;
                                }
                            }
                        }
                        else
                        {
                            for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                            {
                                dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[i, 1]), "", MdlAuto.StrAccYear.Substring(0, 4));
                                if (dt.Rows.Count > 0)
                                {
                                    c1FlexGrid1[i, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                                else
                                {
                                    c1FlexGrid1[i, 13] = 0;
                                }
                            }
                            goto labe1;
                        }
                    }
                    else
                    {
                        for (int k = 2; k < c1FlexGrid1.Rows.Count-1; k++)
                        {
                            dt = bl.SelectPT("", "PayElement", Convert.ToString(c1FlexGrid1[k, 1]), "", MdlAuto.StrAccYear.Substring(0, 4));
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    c1FlexGrid1[k, 3] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 5] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 7] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 9] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 11] = dt.Rows[0]["Amount"].ToString();
                                    c1FlexGrid1[k, 13] = dt.Rows[0]["Amount"].ToString();
                                }
                            }
                        }
                    }
                
                labe1:
                    for (int i = 2; i < c1FlexGrid1.Rows.Count-1; i++)
                    {
                        c1FlexGrid1[i, 15] = (Convert.ToDouble(c1FlexGrid1[i, 3]) + Convert.ToDouble(c1FlexGrid1[i, 5]) +
                            Convert.ToDouble(c1FlexGrid1[i, 7]) + Convert.ToDouble(c1FlexGrid1[i, 9]) + Convert.ToDouble(c1FlexGrid1[i, 11]) +
                            Convert.ToDouble(c1FlexGrid1[i, 13])).ToString();

                        c1FlexGrid1[i, 17] = (Convert.ToDouble(c1FlexGrid1[i, 4]) + Convert.ToDouble(c1FlexGrid1[i, 6]) +
                         Convert.ToDouble(c1FlexGrid1[i, 8]) + Convert.ToDouble(c1FlexGrid1[i, 10]) + Convert.ToDouble(c1FlexGrid1[i, 12]) +
                         Convert.ToDouble(c1FlexGrid1[i, 14])).ToString();

                        DataTable DtElement = new DataTable();
                        DtElement = bl.SelectPT("", "ElementCondition", "", Convert.ToString(c1FlexGrid1[i, 15]), "");
                        if (DtElement.Rows.Count > 0)
                        {
                            c1FlexGrid1[i, 16] = DtElement.Rows[0]["Amount"].ToString();
                        }

                        c1FlexGrid1[i, 18] = Convert.ToInt32((c1FlexGrid1[i, 16])) - Convert.ToInt32((c1FlexGrid1[i, 17]));
                    }

                    for (int k = 3; k < c1FlexGrid1.Cols.Count; k++)
                    {
                        c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, k);
                    }
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                }

                SWRowHeaderNocomp(c1FlexGrid1);

                // c1FlexGrid1[1, 19] = "PT SLAB";
            }
        }
        public void SWRowHeaderNocomp(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 0; y < gv.Rows.Count - 2; y++)
                {
                    gv[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }
        private void button1_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 2;
            CmbQuarter.SelectedIndex = -1;
            CmbPrint.SelectedIndex = -1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGrid1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGrid1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void PTReport_FormClosing(object sender, FormClosingEventArgs e)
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
              //  BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbQuarter_SelectedIndexChanged(object sender, EventArgs e)
        {
            for (int k = 3; k < c1FlexGrid1.Cols.Count; k++)
            {
                c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, k);
            }
            c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
        }
    }
}
