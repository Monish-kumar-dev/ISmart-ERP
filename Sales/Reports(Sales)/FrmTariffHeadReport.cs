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
    public partial class FrmTariffHeadReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        DataTable dt = new DataTable();
        public FrmTariffHeadReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmGRNGateInwardPendRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FrmGRNGateInwardPendRpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmGRNGateInwardPendRpt_Activated(object sender, EventArgs e)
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "";
                        TxtFrom.Focus();
                    }
                }
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {

                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Focus();
                    }
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {

                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                 case "InvoiceNo" :

                    string str1 = "select distinct a.InvoiceNo,a.InvoiceDate from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b,Tbl_Location c where a.LocationCode=c.LocationCode and a.InvoiceNo=b.InvoiceNo and a.InvoiceDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                      if (TxtLocationCode.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }

                      SW.SWComSearch(str1, "InvoiceNo", "a.InvoiceNo", "a.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                 case "TariffNo":

                    string str3 = " SELECT distinct B.TariffNo,d.TariffName FROM Tbl_InvoiceDt1 a,ViwItemAllDetails b,Tbl_InvoiceHd1 c,Tbl_Tariff d,Tbl_Location E where a.PartCode=b.ItemCode and a.InvoiceNo=c.InvoiceNo and b.TariffNo=d.TariffCode AND  C.LocationCode=E.LocationCode and c.InvoiceDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (TxtLocationCode.Text != "")
                    {
                        str3 = str3 + " " + "and" + " " + "c.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                    }
                    //if (TxtInvoiceNo.Text != "")
                    //{
                    //    str3 = str3 + " " + "and" + " " + "a.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                    //}

                    SW.SWComSearch(str3, "TariffNo", " b.TariffNo", "d.TariffName", this, "where", "Tariff/HSN No", "Tariff/HSN Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


                    case "LocationCode":

                    string str2 = "SELECT distinct C.LocationCode,E.LocationName  FROM Tbl_InvoiceDt1 a,ViwItemAllDetails b,Tbl_InvoiceHd1 c,Tbl_Tariff d,Tbl_Location E where a.PartCode=b.ItemCode and a.InvoiceNo=c.InvoiceNo and b.TariffNo=d.TariffCode AND  C.LocationCode=E.LocationCode and c.InvoiceDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                    if (TxtTariff.Text != "")
                    {
                        str2 = str2 + " " + "and" + " " + "B.TariffNo=" + "'" + TxtTariff.Text + "'";
                    }

                    SW.SWComSearch(str2, "LocationCode", "C.LocationCode", "E.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "LocationCode":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "InvoiceNo":
                    TxtInvoiceNo.Text = FrmView.listvar;                    
                    break;
                case "TariffNo":
                    TxtTariff.Text = FrmView.listvar;
                    break;
                           
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtInwardno_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtInwardno_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtInwardno_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtInwardno_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtVendorCode_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtVendorCode_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexGRNInward.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexGRNInward.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexGRNInward.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
            //SW.SWCntrlsClear(this);          
            
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtInvoiceNo.Clear();
            TxtTariff.Clear();
            FlexGRNInward.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }            
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                LoadGRNGateInwardPending();
            }
            else
            {
                MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }
        private void LoadGRNGateInwardPending()
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    FlexGRNInward.Cols = 14;
                    FlexGRNInward.Rows = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = BL.SelectTariffHead(TxtLocationCode.Text, TxtTariff.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess");
                    if (dtM.Rows.Count > 0)
                    {

                        //FlexGRNInward[0, 0] = "SL No";
                        //FlexGRNInward[0, 1] = "HSNNO";
                        //FlexGRNInward[0, 2] = "DESCRIPTION";
                        //FlexGRNInward[0, 3] = "UQC";
                        //FlexGRNInward[0, 4] = "TOTAL QTY";
                        //FlexGRNInward[0, 5] = "TOTAL AMOUNT";
                        //FlexGRNInward[0, 6] = "TAX%";
                        //FlexGRNInward[0, 7] = "CGSTAMOUNT";
                        //FlexGRNInward[0, 8] = "SGSTAMOUNT";
                        //FlexGRNInward[0, 9] = "IGSTAMOUNT";
                        //FlexGRNInward[0, 10] = "UGSTAMOUNT";
                        //FlexGRNInward[0, 11] = "TOTAL TAXABLE VALUE";
                        //FlexGRNInward[0, 12] = "NET AMOUNT";



                        FlexGRNInward[0, 0] = "SL No";
                        FlexGRNInward[0, 1] = "HSNNO";
                        FlexGRNInward[0, 2] = "DESCRIPTION";
                        FlexGRNInward[0, 3] = "UQC";
                        FlexGRNInward[0, 4] = "TOTAL QTY";
                        FlexGRNInward[0, 5] = "TOTAL VALUE";
                        FlexGRNInward[0, 6] = "TAXABLE VALUE";
                        FlexGRNInward[0, 7] = "IGSTAMOUNT";
                        FlexGRNInward[0, 8] = "CGSTAMOUNT";
                        FlexGRNInward[0, 9] = "SGSTAMOUNT";
                        FlexGRNInward[0, 10] = "UGSTAMOUNT";
                        FlexGRNInward[0, 11] = "TOTAL TAX VALUE";
                        FlexGRNInward[0, 12] = "NET AMOUNT";
                        FlexGRNInward[0, 13] = "TAX%";





                        FlexGRNInward.set_ColWidth(0, 50);
                        FlexGRNInward.set_ColWidth(1, 100);
                        FlexGRNInward.set_ColWidth(2, 200);
                        FlexGRNInward.set_ColWidth(3, 250);
                        FlexGRNInward.set_ColWidth(4, 150);
                        FlexGRNInward.set_ColWidth(5, 150);
                        FlexGRNInward.set_ColWidth(6, 150);
                        FlexGRNInward.set_ColWidth(7, 150);
                        FlexGRNInward.set_ColWidth(8, 100);
                        FlexGRNInward.set_ColWidth(9, 100);
                        FlexGRNInward.set_ColWidth(10, 100);
                        FlexGRNInward.set_ColWidth(11, 150);
                        FlexGRNInward.set_ColWidth(12, 150);

                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            //FlexGRNInward.Rows = FlexGRNInward.Rows + 1;
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 1] = dtM.Rows[i]["HSNNO"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 2] = dtM.Rows[i]["DESCRIPTION"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 3] = dtM.Rows[i]["UOM"].ToString() + "-" + SW.SWGet_Name("uomname", "Tbl_uom", "uomcode", dtM.Rows[i]["UOM"].ToString());
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 4] = dtM.Rows[i]["TOTALQTY"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 5] = dtM.Rows[i]["TOTALAMOUNT"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 6] = dtM.Rows[i]["TAX"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 7] = dtM.Rows[i]["CGSTAMOUNT"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 8] = dtM.Rows[i]["SGSTAMOUNT"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 9] = dtM.Rows[i]["IGSTAMOUNT"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 10] = dtM.Rows[i]["UGSTAMOUNT"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 11] = dtM.Rows[i]["TOTALTAXABLEVALUE"].ToString();
                            //FlexGRNInward[FlexGRNInward.Rows - 1, 12] = dtM.Rows[i]["Netamount"].ToString();
                            //j++;

                            FlexGRNInward.Rows = FlexGRNInward.Rows + 1;
                            FlexGRNInward[FlexGRNInward.Rows - 1, 1] = dtM.Rows[i]["HSNNO"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 2] = dtM.Rows[i]["DESCRIPTION"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 3] = dtM.Rows[i]["UOM"].ToString() + "-" + SW.SWGet_Name("uomname", "Tbl_uom", "uomcode", dtM.Rows[i]["UOM"].ToString());
                            FlexGRNInward[FlexGRNInward.Rows - 1, 4] = dtM.Rows[i]["TOTALQTY"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 5] = dtM.Rows[i]["Netamount"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 6] = dtM.Rows[i]["TOTALAMOUNT"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 7] = dtM.Rows[i]["IGSTAMOUNT"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 8] = dtM.Rows[i]["CGSTAMOUNT"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 9] = dtM.Rows[i]["SGSTAMOUNT"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 10] = dtM.Rows[i]["UGSTAMOUNT"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 11] = dtM.Rows[i]["TOTALTAXABLEVALUE"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 12] = dtM.Rows[i]["Netamount"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 13] = dtM.Rows[i]["TAX"].ToString();
                            j++;
                        }
                        SW.SWRowHeaderNocomp(FlexGRNInward);
                        FlexGRNInward.AutoSizeCols();
                        FlexGRNInward.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 0, "TOTAL");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 4, "TOTALQTY");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 5, "TOTALAMOUNT");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 6, "TOTALAMOUNT");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 7, "CGSTAMOUNT");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 8, "SGSTAMOUNT");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 9, "IGSTAMOUNT");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 10, "UGSTAMOUNT");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 11, "TOTALTAXABLEVALUE");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Netamount");
                        FlexGRNInward.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Netamount");
                    }
                }
                else
                {
                    MessageBox.Show("Please Select the LocationCode");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            //try
            //{
            //    //GrdType.Rows.Clear();
            //    DataTable DT = new DataTable();
            //    DT = BL.SelectTariffHead(TxtLocationCode.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess");
            //    if (DT.Rows.Count > 0)
            //    {
            //        FlexGRNInward.DataSource = DT;
            //    }
            //    FlexGRNInward.AutoSizeCols();

            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}         

        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("InvoiceNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InvoiceNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                   // e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("InvoiceNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    // e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTariff_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("TariffNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTariff_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TariffNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    // e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTariff_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("TariffNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TariffheadReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    // e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFrom);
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTo);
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
