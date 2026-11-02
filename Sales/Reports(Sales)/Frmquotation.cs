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
    public partial class Frmquotation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public Frmquotation()
        {
            InitializeComponent();
        }

        private void Frmquotation_FormClosing(object sender, FormClosingEventArgs e)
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

        private void Frmquotation_Load(object sender, EventArgs e)
        {

            label5.Visible = false;
            TxtPartCode.Visible = false;
            TxtPartName.Visible = false;
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
       }

        private void Frmquotation_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void Frmquotation_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {

                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdEnquiry.Rows = 0;
            GrdEnquiry.DataSource = null;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbType.Text == "Summary Report")
            {

                label5.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                LoadReport1();
             }

            else {

               // label5.Visible = false;
               // TxtPartCode.Visible = false;
               // TxtPartName.Visible = false;
               // LoadReport2();
                   }
        }
        public void LoadReport1()
        {

            GrdEnquiry.Cols = 12;
            GrdEnquiry.Rows = 1;
            DataTable dtM = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            dtM = Bl.SelectQuotationRptNew(TxtlocationCode.Text, TxtQuotationNo.Text, TxtCustCode.Text, TxtEnquiryNo.Text, TxtFrom.Text, TxtTo.Text, "", "btnProcess");
            if (dtM.Rows.Count > 0)
            {
                GrdEnquiry.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdEnquiry.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GrdEnquiry.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdEnquiry.AllowDragging = AllowDraggingEnum.Both;
                GrdEnquiry.AllowFreezing = AllowFreezingEnum.Both;

                GrdEnquiry[0, 0] = "Quotation No";
                GrdEnquiry[0, 1] = "Quotation Date";
                GrdEnquiry[0, 2] = "Customer Code";
                GrdEnquiry[0, 3] = "Customer Name";
                GrdEnquiry[0, 4] = "Quotation Type";
                GrdEnquiry[0, 5] = "Enquiry No";
                GrdEnquiry[0, 6] = "Enquiry Date";
                GrdEnquiry[0, 7] = "Enquiry Type";
                GrdEnquiry[0, 8] = "Sub Total";
                GrdEnquiry[0, 9] = "Other Cost";
                GrdEnquiry[0, 10] = "Amount";
                GrdEnquiry[0, 11] = "Total Amount";

                GrdEnquiry.set_ColWidth(0, 200);
                GrdEnquiry.set_ColWidth(1, 110);
                GrdEnquiry.set_ColWidth(2, 150);
                GrdEnquiry.set_ColWidth(3, 200);
                GrdEnquiry.set_ColWidth(4, 180);
                GrdEnquiry.set_ColWidth(5, 110);
                GrdEnquiry.set_ColWidth(6, 150);
                GrdEnquiry.set_ColWidth(7, 120);
                GrdEnquiry.set_ColWidth(8, 110);
                GrdEnquiry.set_ColWidth(9, 200);
                GrdEnquiry.set_ColWidth(10, 100);
                GrdEnquiry.set_ColWidth(11, 100);
          
               int j = 0;
                for (int i = 0; i < dtM.Rows.Count; i++)
                {
                    GrdEnquiry.Rows = GrdEnquiry.Rows + 1;
                    GrdEnquiry[GrdEnquiry.Rows - 1, 0] = dtM.Rows[i]["QuotationNo"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                    GrdEnquiry[GrdEnquiry.Rows - 1, 2] = dtM.Rows[i]["CustomerCode"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 3] = dtM.Rows[i]["CustomerName"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 4] = dtM.Rows[i]["QuotationType"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 5] = dtM.Rows[i]["EnquiryNo"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 6] = Convert.ToDateTime(dtM.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                    GrdEnquiry[GrdEnquiry.Rows - 1, 7] = dtM.Rows[i]["EnquiryType"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 8] = dtM.Rows[i]["SubTotal"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 9] = dtM.Rows[i]["AdditionalCharges"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 10] = dtM.Rows[i]["SubToTal"].ToString();
                    GrdEnquiry[GrdEnquiry.Rows - 1, 11] = dtM.Rows[i]["TotalAmount"];
 
                    j++;
                }
            }

       GrdEnquiry.Subtotal(AggregateEnum.Clear);
                    for (int c = 8; c < GrdEnquiry.Cols; c++)
                    {
                       
                            GrdEnquiry.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");

                            GrdEnquiry.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        }
                    }
        
         private void TxtQuotationNo_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("Quotation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Frmquotation");
                FrmV.Show(this);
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
                    case "Quotation":
                        TxtQuotationNo.Text = FrmView.listvar;
                        txtqudate.Text = FrmView.ListSubVar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "EnquiryNo":
                        TxtEnquiryNo.Text = FrmView.listvar;
                        TxtEnquiryDate.Text = FrmView.ListSubVar;
                        break;

                    case "LocationCode":
                        TxtlocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Frmquotation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

       }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EnquiryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Frmquotation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Quotation":

                        if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text != "" && TxtPartCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.QuotationNo,a.QuotationDate from quotation2 A  where A.LocationCode = '" + TxtlocationCode.Text + "'", "Quotation", "A.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;
                    case "Customer":

                        if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text != "" && TxtPartCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.CustomerCode,a.CustomerName from quotation2 A where  A.QuotationNo = '" + TxtQuotationNo.Text + "' and A.LocationCode = '" + TxtlocationCode.Text + "'", "Customer", "A.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;
                    case "EnquiryNo":

                        if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text == "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text == "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtlocationCode.Text != "" && TxtQuotationNo.Text != "" && TxtEnquiryNo.Text != "" && TxtCustCode.Text != "" && TxtPartCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.EnquiryNo,a.EnquiryDate from quotation2 A where  A.CustomerCode = '" + TxtCustCode.Text + "' and A.QuotationNo = '" + TxtQuotationNo.Text + "'", "EnquiryNo", "A.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;



                
              
                    case "LocationCode":
                         string string5 = "select  distinct a.LocationCode,b.LocationName from Tbl_EnquiryHD a,Tbl_Location b where a.LocationCode=b.LocationCode and EnquiryDate between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                         //if (TxtLocationCode.Text != "")
                         //{
                         //    string4 = string4 + "and" + " " + "b.InvoiceNo=" + "'" + TxtLocationCode.Text + "'";
                         //}
                         //if (TxtPartCode.Text != "")
                         //{
                         //    string4 = string4 + "and" + " " + "b.PartCode=" + "'" + TxtPartCode.Text + "'";
                         //}
                         if (TxtlocationCode.Text != "")
                         {
                             string5 = string5 + "and" + " " + "a.LocationCode" + "'" + TxtlocationCode.Text + "'";
                         }
                         SW.SWComSearch(string5, "LocationCode", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                         break;
           
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtlocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Frmquotation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtlocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void LblType_Click(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }


    }
}
            
        


   

