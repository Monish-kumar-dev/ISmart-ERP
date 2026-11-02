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
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmEnquiryReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmEnquiryReport()
        {
            InitializeComponent();
        }

        private void TxtEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EnquiryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                FrmV.Show(this);
             }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EnquiryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                        Callsearch("EnquiryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                        FrmV.Show(this);
                        e.Handled = true;
               }
                  
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PreparedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PreparedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("PreparedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            dateTimePicker1.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            //if (Convert.ToDateTime(dateTimePicker1.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(dateTimePicker1.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            //{
            //    dateTimePicker1.Text = "";
            //    MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            //}
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            dateTimePicker2.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                dateTimePicker2.Text = "";
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EnquiryNo":
                        if (CmbEnquiryType.Text != "")
                        {
                            string string1 = "select distinct a.EnquiryNo,a.EnquiryDate from ViwEnquirySummaryReport a  where a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103) and a.EnquiryType='" + CmbEnquiryType.Text + "'";

                            if (TxtCustomerCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustomerCode.Text + "'";
                            }
                            if (TxtPreparedBy.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.PreparedBy=" + "'" + TxtPreparedBy.Text + "'";
                            }
                            if(TxtStatus.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.Status=" + "'" + TxtStatus.Text + "'";
                            }
                            SW.SWComSearch(string1, "EnquiryNo", "a.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string string1 = "select distinct a.EnquiryNo,a.EnquiryDate from ViwEnquirySummaryReport a  where a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103)";

                            if (TxtCustomerCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustomerCode.Text + "'";
                            }
                            if (TxtPreparedBy.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.PreparedBy=" + "'" + TxtPreparedBy.Text + "'";
                            }
                            if (TxtStatus.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.Status=" + "'" + TxtStatus.Text + "'";
                            }
                            SW.SWComSearch(string1, "EnquiryNo", "a.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                            break;

                    case "Customer":
                            if (CmbEnquiryType.Text != "")
                            {
                                string string2 = "select distinct a.CustomerCode,a.CustomerName from ViwEnquirySummaryReport a  where  a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103) and a.EnquiryType='" + CmbEnquiryType.Text + "'";

                                if (TxtEnquiryNo.Text != "")
                                {
                                    string2 = string2 + "and" + " " + "a.EnquiryNo=" + "'" + TxtEnquiryNo.Text + "'";
                                }
                                if (TxtPreparedBy.Text != "")
                                {
                                    string2 = string2 + "and" + " " + "a.PreparedBy=" + "'" + TxtPreparedBy.Text + "'";
                                }
                                if (TxtStatus.Text != "")
                                {
                                    string2 = string2 + "and" + " " + "a.Status=" + "'" + TxtStatus.Text + "'";
                                }
                                SW.SWComSearch(string2, "Customer", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                string string2 = "select distinct a.CustomerCode,a.CustomerName from ViwEnquirySummaryReport a  where a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103)";

                                if (TxtEnquiryNo.Text != "")
                                {
                                    string2 = string2 + "and" + " " + "a.EnquiryNo=" + "'" + TxtEnquiryNo.Text + "'";
                                }
                                if (TxtPreparedBy.Text != "")
                                {
                                    string2 = string2 + "and" + " " + "a.PreparedBy=" + "'" + TxtPreparedBy.Text + "'";
                                }
                                if (TxtStatus.Text != "")
                                {
                                    string2 = string2 + "and" + " " + "a.Status=" + "'" + TxtStatus.Text + "'";
                                }
                                SW.SWComSearch(string2, "Customer", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            break;

                    case "PreparedBy":
                            if (CmbEnquiryType.Text != "")
                            {
                                string string3 = "select distinct a.PreparedBy from ViwEnquirySummaryReport a  where a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103) and a.EnquiryType='" + CmbEnquiryType.Text + "'";

                                if (TxtEnquiryNo.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.EnquiryNo=" + "'" + TxtEnquiryNo.Text + "'";
                                }
                                if (TxtCustomerCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustomerCode.Text + "'";
                                }
                                if (TxtStatus.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.Status=" + "'" + TxtStatus.Text + "'";
                                }
                                SW.SWComSearch(string3, "PreparedBy", "a.PreparedBy", "", this, "where", "Prepared By", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                string string3 = "select distinct a.PreparedBy from ViwEnquirySummaryReport a  where  a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103)";

                                if (TxtEnquiryNo.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.EnquiryNo=" + "'" + TxtEnquiryNo.Text + "'";
                                }
                                if (TxtCustomerCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustomerCode.Text + "'";
                                }
                                if (TxtStatus.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.Status=" + "'" + TxtStatus.Text + "'";
                                }
                                SW.SWComSearch(string3, "PreparedBy", "a.PreparedBy", "", this, "where", "Prepared By", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        break;

                    case "Status":
                        if (CmbEnquiryType.Text != "")
                        {
                            string string3 = "select distinct a.status from ViwEnquirySummaryReport a  where a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103) and a.EnquiryType='" + CmbEnquiryType.Text + "'";

                            if (TxtEnquiryNo.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.EnquiryNo=" + "'" + TxtEnquiryNo.Text + "'";
                            }
                            if (TxtCustomerCode.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustomerCode.Text + "'";
                            }
                            if (TxtPreparedBy.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.PreparedBy=" + "'" + TxtPreparedBy.Text + "'";
                            }
                            SW.SWComSearch(string3, "Status", "a.status", "", this, "where", "Status", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string string3 = "select distinct a.status from ViwEnquirySummaryReport a  where  a.EnquiryDate between convert(datetime, '" + (dateTimePicker1.Text) + "',103) and convert(datetime,'" + (dateTimePicker2.Text) + "',103)";

                            if (TxtEnquiryNo.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.EnquiryNo=" + "'" + TxtEnquiryNo.Text + "'";
                            }
                            if (TxtCustomerCode.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustomerCode.Text + "'";
                            }
                            if (TxtPreparedBy.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.PreparedBy=" + "'" + TxtPreparedBy.Text + "'";
                            }
                            SW.SWComSearch(string3, "Status", "a.status", "", this, "where", "Status", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "EnquiryNo":
                        TxtEnquiryNo.Text = FrmView.listvar;
                        //TxtEnquiryDate.Text = FrmView.ListSubVar;
                        break;

                    case "Customer":
                        TxtCustomerCode.Text = FrmView.listvar;
                        TxtCustomerName.Text = FrmView.ListSubVar;
                        break;

                    case "PreparedBy":
                        TxtPreparedBy.Text = FrmView.listvar;
                        break;

                    case "Status":
                        TxtStatus.Text = FrmView.listvar;
                        break;
    
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdEnquiry.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdEnquiry.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdEnquiry.PrintGrid("EnquiryReport",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (CmbType.Text == "Summary Report")
                    {
                        LoadSummary();
                    }
                    else if (CmbType.Text == "Detailed Report")
                    {
                        LoadDetailed();
                    }
                }
                else
                {
                    MessageBox.Show("Type Should Not be Empty");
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

        private void LoadSummary()
        {
            GrdEnquiry.Cols = 15;
            GrdEnquiry.Rows = 1;

            GrdEnquiry[0, 0] = "SI No";
            GrdEnquiry[0, 1] = "Enquiry No";
            GrdEnquiry[0, 2] = "Enquiry Date";
            GrdEnquiry[0, 3] = "Enquiry Type";
            
            GrdEnquiry[0, 4] = "Customer Code";
            GrdEnquiry[0, 5] = "Customer Name";
            GrdEnquiry[0, 6] = "Customer Enquiry No";
            GrdEnquiry[0, 7] = "Customer Enquiry Date";
            GrdEnquiry[0, 8] = "Due Date";
            GrdEnquiry[0, 9] = "Status";
            GrdEnquiry[0, 10] = "Assign To";
            GrdEnquiry[0, 11] = "Mode Of Enquiry";
            GrdEnquiry[0, 12] = "Prepared By";
            GrdEnquiry[0, 13] = "QuotationNo";
            GrdEnquiry[0, 14] = "QuotationDate";

            DataTable dt = new DataTable();
            dt = BL.EnquiryReport(TxtEnquiryNo.Text,dateTimePicker1.Text,dateTimePicker2.Text,MdlAuto.StrAccYear,TxtCustomerCode.Text,TxtPreparedBy.Text,TxtStatus.Text,"Summary");

            int j = 0;
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                GrdEnquiry.Rows = GrdEnquiry.Rows + 1;
                GrdEnquiry[GrdEnquiry.Rows - 1, 1] = dt.Rows[i]["EnquiryNo"].ToString();
                if (dt.Rows[i]["EnquiryDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 2] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 2] = Convert.ToDateTime(dt.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                }
                GrdEnquiry[GrdEnquiry.Rows - 1, 3] = dt.Rows[i]["EnquiryType"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 4] = dt.Rows[i]["CustomerCode"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 5] = dt.Rows[i]["CustomerName"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 6] = dt.Rows[i]["CustEnquiryNo"].ToString();
                if (dt.Rows[i]["CustEnquiryDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 7] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 7] = Convert.ToDateTime(dt.Rows[i]["CustEnquiryDate"]).ToString("dd/MM/yyyy");
                }
                if (dt.Rows[i]["DueDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 8] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 8] = Convert.ToDateTime(dt.Rows[i]["DueDate"]).ToString("dd/MM/yyyy");
                }
                GrdEnquiry[GrdEnquiry.Rows - 1, 9] = dt.Rows[i]["Status"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 10] = dt.Rows[i]["ContactPerson"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 11] = dt.Rows[i]["Mode Of Enquiry"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 12] = dt.Rows[i]["PreparedBy"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 13] = dt.Rows[i]["QuotationNo"].ToString();
                if (dt.Rows[i]["QuotationDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 14] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 14] = Convert.ToDateTime(dt.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                }
                j++;
            }
            SW.SWRowHeaderNocomp(GrdEnquiry);
            GrdEnquiry.AutoSizeCols();
        }

        private void LoadDetailed()
        {
            GrdEnquiry.Cols = 17;
            GrdEnquiry.Rows = 1;

            GrdEnquiry[0, 0] = "SI No";
            GrdEnquiry[0, 1] = "Enquiry No";
            GrdEnquiry[0, 2] = "Enquiry Date";
            GrdEnquiry[0, 3] = "Enquiry Type";

            GrdEnquiry[0, 4] = "Customer Code";
            GrdEnquiry[0, 5] = "Customer Name";
            GrdEnquiry[0, 6] = "Customer Enquiry No";
            GrdEnquiry[0, 7] = "Customer Enquiry Date";
            GrdEnquiry[0, 8] = "Due Date";
            GrdEnquiry[0, 9] = "Status";
            GrdEnquiry[0, 10] = "Assign To";
            GrdEnquiry[0, 11] = "Mode Of Enquiry";
            GrdEnquiry[0, 12] = "Prepared By";
            GrdEnquiry[0, 13] = "Quotation No";
            GrdEnquiry[0, 14] = "Quotation Date";
            GrdEnquiry[0, 15] = "Item Code";
            GrdEnquiry[0, 16] = "Item Name";

            DataTable dt = new DataTable();
            dt = BL.EnquiryReport(TxtEnquiryNo.Text, dateTimePicker1.Text, dateTimePicker2.Text, MdlAuto.StrAccYear, TxtCustomerCode.Text, TxtPreparedBy.Text, TxtStatus.Text, "Detailed");

            int j = 0;
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                GrdEnquiry.Rows = GrdEnquiry.Rows + 1;
                //GrdEnquiry.Rows[i , 9].Cells[9].Style.BackColor = Color.Red;
                GrdEnquiry[GrdEnquiry.Rows - 1, 1] = dt.Rows[i]["EnquiryNo"].ToString();
                if (dt.Rows[i]["EnquiryDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 2] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 2] = Convert.ToDateTime(dt.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                }
                GrdEnquiry[GrdEnquiry.Rows - 1, 3] = dt.Rows[i]["EnquiryType"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 4] = dt.Rows[i]["CustomerCode"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 5] = dt.Rows[i]["CustomerName"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 6] = dt.Rows[i]["CustEnquiryNo"].ToString();
                if (dt.Rows[i]["CustEnquiryDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 7] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 7] = Convert.ToDateTime(dt.Rows[i]["CustEnquiryDate"]).ToString("dd/MM/yyyy");
                }
                if (dt.Rows[i]["DueDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 8] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 8] = Convert.ToDateTime(dt.Rows[i]["DueDate"]).ToString("dd/MM/yyyy");
                }
                GrdEnquiry[GrdEnquiry.Rows - 1, 9] = dt.Rows[i]["Status"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 10] = dt.Rows[i]["ContactPerson"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 11] = dt.Rows[i]["Mode Of Enquiry"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 12] = dt.Rows[i]["PreparedBy"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 13] = dt.Rows[i]["QuotationNo"].ToString();
                if (dt.Rows[i]["QuotationDate"].ToString() == "")
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 14] = "";
                }
                else
                {
                    GrdEnquiry[GrdEnquiry.Rows - 1, 14] = Convert.ToDateTime(dt.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                }
                GrdEnquiry[GrdEnquiry.Rows - 1, 15] = dt.Rows[i]["PartNo"].ToString();
                GrdEnquiry[GrdEnquiry.Rows - 1, 16] = dt.Rows[i]["PartName"].ToString();
                j++;
            }
            SW.SWRowHeaderNocomp(GrdEnquiry);
            GrdEnquiry.AutoSizeCols();
            //GrdEnquiry.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdEnquiry.Rows - 1, 9, 0, 0, Color.LightBlue);
        }

        private void FrmEnquiryReport_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Enquiry Summary Report");
            dateTimePicker1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            dateTimePicker2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtEnquiryNo.Clear();
            TxtCustomerCode.Clear();
            TxtCustomerName.Clear();
            TxtStatus.Clear();
            TxtPreparedBy.Clear();
            CmbType.SelectedIndex = -1;
            CmbEnquiryType.SelectedIndex = -1;
            //TxtStatus.SelectedIndex = -1;
            GrdEnquiry.Rows = 1;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtEnquiryNo.Clear();
            TxtCustomerCode.Clear();
            TxtCustomerName.Clear();
            TxtPreparedBy.Clear();
            TxtStatus.Clear();
            CmbType.SelectedIndex = -1;
            CmbEnquiryType.SelectedIndex = -1;
            //TxtStatus.SelectedIndex = -1;
            GrdEnquiry.Rows = 1;
        }

        private void TxtStatus_MouseClick(object sender, MouseEventArgs e)
        {
            //try
            //{
            //    Callsearch("Status");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
            //    FrmV.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtStatus_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Status");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStatus_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Status");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Status");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
