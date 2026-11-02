using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmSaleDetailsAll : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        DataTable dt = new DataTable();
        SqlConnection con;

        public FrmSaleDetailsAll()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmSaleDetailsAll_Load(object sender, EventArgs e)
        {
            try
            {

                rdoPrimary.Checked = true;
                SW.SWFormColor(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnShow_Click(object sender, EventArgs e)
        {
            try
            {
                if (Convert.ToDateTime(dtpFromDate.Value.ToString("yyyy-MM-dd")) > Convert.ToDateTime(dtpToDate.Value.ToString("yyyy-MM-dd")))
                {
                    MessageBox.Show("From date should not be greater than to date !!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }
                Cursor.Current = Cursors.WaitCursor;
                con = SW.SwotConnection();
                con.Open();
                DataTable dt = new DataTable();
                String startDate;
                String endDate;
                String type;
                
                startDate = dtpFromDate.Value.ToString("dd-MMM-yyyy");
                endDate = dtpToDate.Value.ToString("dd-MMM-yyyy");
                if (rdoPrimary.Checked == true)
                {
                    type = "PRI";
                }
                else
                {
                    type = "SEC";
                }

                dt = BL.SalesDetailsAll(MdlAuto.StrAccYear, startDate, endDate, type);

                if (dt.Rows.Count > 0)
                {
                    FlexSalesReport.Redraw = C1.Win.C1FlexGrid.Classic.RedrawSettings.flexRDNone;
                    FlexSalesReport.Rows = 2;
                    FlexSalesReport.FixedRows = 2;
                    FlexSalesReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    if (rdoPrimary.Checked == true)
                    {
                        FlexSalesReport.Cols = 20;
                        FlexSalesReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexSalesReport.Cols - 1, "PRIMARY SALE DETAILS FROM - " + dtpFromDate.Value.ToString("dd-MMM-yyyy") + " | TO - " + dtpToDate.Value.ToString("dd-MMM-yyyy"));
                    }
                    else
                    {
                        FlexSalesReport.Cols = 21;
                        FlexSalesReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexSalesReport.Cols - 1, "SECONDARY SALE DETAILS FROM - " + dtpFromDate.Value.ToString("dd-MMM-yyyy") + " | TO - " + dtpToDate.Value.ToString("dd-MMM-yyyy"));
                    }

                    FlexSalesReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, FlexSalesReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FlexSalesReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, FlexSalesReport.Cols - 1, true);
                    if (rdoSecondary.Checked == true)
                    {
                    
                    FlexSalesReport[1, 0] = "ARD CODE";
                    FlexSalesReport[1, 1] = "ARD NAME";
                    FlexSalesReport[1, 2] = "INVOICE NO.";
                    FlexSalesReport[1, 3] = "INV. DATE";                    
                    FlexSalesReport[1, 4] = "CUSTOMER CODE";
                    FlexSalesReport[1, 5] = "CUSTOMER NAME";
                    FlexSalesReport[1, 6] = "AREA NAME";
                    FlexSalesReport[1, 7] = "DISTRICT";
                    FlexSalesReport[1, 8] = "STATE";
                    FlexSalesReport[1, 9] = "CATEGORY";
                    FlexSalesReport[1, 10] = "ITEM CODE";
                    FlexSalesReport[1, 11] = "ITEM NAME";
                    FlexSalesReport[1, 12] = "MODEL";
                    FlexSalesReport[1, 13] = "QUANTITY";
                    FlexSalesReport[1, 14] = "BASIC VALUE";
                    FlexSalesReport[1, 15] = "DISCOUNTS";
                    FlexSalesReport[1, 16] = "NET SALE";
                    FlexSalesReport[1, 17] = "TAX VALUE";
                    FlexSalesReport[1, 18] = "TOTAL VALUE";
                    FlexSalesReport[1, 19] = "ASO CODE";
                    FlexSalesReport[1, 20] = "ASO NAME";
                    }
                    else if (rdoPrimary.Checked == true)
                    {
                        FlexSalesReport[1, 0] = "ARD CODE";
                        FlexSalesReport[1, 1] = "ARD NAME";
                        FlexSalesReport[1, 2] = "INVOICE NO.";
                        FlexSalesReport[1, 3] = "INV. DATE";
                        FlexSalesReport[1, 4] = "CUSTOMER CODE";
                        FlexSalesReport[1, 5] = "CUSTOMER NAME";
                        FlexSalesReport[1, 6] = "AREA NAME";
                        FlexSalesReport[1, 7] = "DISTRICT";
                        FlexSalesReport[1, 8] = "STATE";
                        FlexSalesReport[1, 9] = "CATEGORY";
                        FlexSalesReport[1, 10] = "ITEM CODE";
                        FlexSalesReport[1, 11] = "ITEM NAME";
                        FlexSalesReport[1, 12] = "MODEL";
                        FlexSalesReport[1, 13] = "QUANTITY";
                        FlexSalesReport[1, 14] = "BASIC VALUE";
                        FlexSalesReport[1, 15] = "DISCOUNTS";
                        FlexSalesReport[1, 16] = "NET SALE";
                        FlexSalesReport[1, 17] = "ED VALUE";
                        FlexSalesReport[1, 18] = "TAX VALUE";
                        FlexSalesReport[1, 19] = "TOTAL VALUE";
                        
                    }
                    FlexSalesReport.set_ColWidth(1, 200);
                    FlexSalesReport.set_ColWidth(5, 200);
                    FlexSalesReport.set_ColWidth(11, 200);
                    FlexSalesReport.set_MergeRow(0, true);
                  
                    
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlexSalesReport.Rows = FlexSalesReport.Rows + 1;
                        if (rdoSecondary.Checked == true)
                        {
                        FlexSalesReport[FlexSalesReport.Rows - 1, 0] = dt.Rows[i]["LocationCode"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 1] = dt.Rows[i]["LocationName"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 2] = dt.Rows[i]["InvoiceNo"];                        
                        FlexSalesReport[FlexSalesReport.Rows - 1, 3] = Convert.ToDateTime( dt.Rows[i]["InvoiceDate"]).ToString("dd-MMM-yyyy");
                        FlexSalesReport[FlexSalesReport.Rows - 1, 4] = dt.Rows[i]["CustomerCode"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 5] = dt.Rows[i]["CustomerName"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 6] = dt.Rows[i]["AreaName"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 7] = dt.Rows[i]["District"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 8] = dt.Rows[i]["STATE"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 9] = dt.Rows[i]["Category"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 10] = dt.Rows[i]["ProductCode"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 11] = dt.Rows[i]["ItemName"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 12] = dt.Rows[i]["Model"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 13] = dt.Rows[i]["Quantity"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 14] = dt.Rows[i]["ProdBasic"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 15] = dt.Rows[i]["ProdDisc"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 16] = dt.Rows[i]["NetSaleValue"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 17] = dt.Rows[i]["TaxAmount"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 18] = dt.Rows[i]["TotalAmount"];                       
                        FlexSalesReport[FlexSalesReport.Rows - 1, 19] = dt.Rows[i]["AsoCode"];
                        FlexSalesReport[FlexSalesReport.Rows - 1, 20] = dt.Rows[i]["AsoName"];
                        }
                        else if (rdoPrimary.Checked == true)
                        {
                            FlexSalesReport[FlexSalesReport.Rows - 1, 0] = dt.Rows[i]["LocationCode"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 1] = dt.Rows[i]["LocationName"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 2] = dt.Rows[i]["InvoiceNo"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 3] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd-MMM-yyyy");
                            FlexSalesReport[FlexSalesReport.Rows - 1, 4] = dt.Rows[i]["CustomerCode"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 5] = dt.Rows[i]["CustomerName"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 6] = dt.Rows[i]["AreaName"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 7] = dt.Rows[i]["District"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 8] = dt.Rows[i]["STATE"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 9] = dt.Rows[i]["Category"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 10] = dt.Rows[i]["ProductCode"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 11] = dt.Rows[i]["ItemName"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 12] = dt.Rows[i]["Model"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 13] = dt.Rows[i]["Quantity"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 14] = dt.Rows[i]["ProdBasic"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 15] = dt.Rows[i]["ProdDisc"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 16] = dt.Rows[i]["NetSaleValue"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 17] = dt.Rows[i]["EDAmount"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 18] = dt.Rows[i]["TaxAmount"];
                            FlexSalesReport[FlexSalesReport.Rows - 1, 19] = dt.Rows[i]["TotalAmount"];   
                        }
                    }
                    FlexSalesReport.Redraw = C1.Win.C1FlexGrid.Classic.RedrawSettings.flexRDDirect;
                    Cursor.Current = Cursors.Default;
                }
                    
                else
                {
                    Cursor.Current = Cursors.Default;
                    MessageBox.Show("No Details Found!!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                Cursor.Current = Cursors.Default;
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FrmSaleDetailsAll_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSaleDetailsAll_FormClosing(object sender, FormClosingEventArgs e)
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
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexSalesReport.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void rdoPrimary_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                FlexSalesReport.Rows = 0;
                FlexSalesReport.Rows = 1;
                FlexSalesReport.FixedRows = 1;
                FlexSalesReport.Cols = 1;
            }
            catch (Exception ex)
            {

            }
       }
    }
}
