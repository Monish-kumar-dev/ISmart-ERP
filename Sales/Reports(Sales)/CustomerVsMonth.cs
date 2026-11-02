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
    public partial class CustomerVsMonth : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public CustomerVsMonth()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from ViwTallyinvoice where substring(datename(MONTH,InvoiceDate),1,3)='" + CmbMonth.Text + "' and YEAR(InvoiceDate)='"+ TxtSchYear.Text +"'", "Customer", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;
                }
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

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerVsMonth");
                    FrmV.Show(this);
                    e.Handled = true;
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerVsMonth");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerVsMonth");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void txtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (CmbMonth.Text != "")
                    {
                        if (TxtSchYear.Text != "")
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerVsMonth");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please Select Year", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Month", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select LocationCode", SW.strCompanyName);
                    return;
                }          
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if (CmbMonth.Text != "")
                    {
                        if (TxtSchYear.Text != "")
                        {
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("Customer");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerVsMonth");
                                FrmV.Show(this);
                                e.Handled = true;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Year", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Month", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select LocationCode", SW.strCompanyName);
                    return;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (CmbMonth.Text != "")
                        {
                            if (TxtSchYear.Text != "")
                            {
                                Callsearch("Customer");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerVsMonth");
                                FrmV.Show(this);
                                e.Handled = true;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Year", SW.strCompanyName);
                            return;
                        }
                    }

                    else
                    {
                        MessageBox.Show("Please Select Month", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select LocationCode", SW.strCompanyName);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdCustVsMon.Cols = 14;
            GrdCustVsMon.Rows = 1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }     
            LblSchMon.Visible = true;
            //CmbMonth.SelectedIndex = 0;           
        }

        public void TallyLoadReport()
        {
            try
            {
                GrdCustVsMon.Cols = 17;
                GrdCustVsMon.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectCustVsMonthRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbMonth.Text, TxtSchYear.Text, "TallyInvoiceReport");
                if (dtM.Rows.Count > 0)
                {
                    GrdCustVsMon.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdCustVsMon.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdCustVsMon.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdCustVsMon.AllowDragging = AllowDraggingEnum.Both;
                    GrdCustVsMon.AllowFreezing = AllowFreezingEnum.Both;

                    GrdCustVsMon[0, 0] = "VOUCHER NO";
                    GrdCustVsMon[0, 1] = "VOUCHER DATE";
                    GrdCustVsMon[0, 2] = "VOUCHER TYPE";
                    GrdCustVsMon[0, 3] = "PARTY NAME";
                    GrdCustVsMon[0, 4] = "CATEGORY";
                    GrdCustVsMon[0, 5] = "SALES AMOUNT";
                    GrdCustVsMon[0, 6] = "PACKING";
                    GrdCustVsMon[0, 7] = "CENVAT";
                    GrdCustVsMon[0, 8] = "EDUCATIONAL CESS";
                    GrdCustVsMon[0, 9] = "SH CESS";
                    GrdCustVsMon[0, 10] = "VAT5%";
                    GrdCustVsMon[0, 11] = "VAT14.5%";
                    GrdCustVsMon[0, 12] = "TCS1%";
                    GrdCustVsMon[0, 13] = "CST2%";
                    GrdCustVsMon[0, 14] = "FREIGHT AMOUNT";
                    GrdCustVsMon[0, 15] = "NARRATION";
                    GrdCustVsMon[0, 16] = "TOTAL AMOUNT";

                    //GrdInv.OutlineCol = 0;
                    GrdCustVsMon.set_ColWidth(0, 200);
                    GrdCustVsMon.set_ColWidth(1, 100);
                    GrdCustVsMon.set_ColWidth(2, 150);
                    GrdCustVsMon.set_ColWidth(3, 200);
                    GrdCustVsMon.set_ColWidth(4, 150);
                    GrdCustVsMon.set_ColWidth(5, 150);
                    GrdCustVsMon.set_ColWidth(6, 100);
                    GrdCustVsMon.set_ColWidth(7, 100);
                    GrdCustVsMon.set_ColWidth(8, 150);
                    GrdCustVsMon.set_ColWidth(9, 100);
                    GrdCustVsMon.set_ColWidth(10, 100);
                    GrdCustVsMon.set_ColWidth(11, 100);
                    GrdCustVsMon.set_ColWidth(12, 100);
                    GrdCustVsMon.set_ColWidth(13, 100);
                    GrdCustVsMon.set_ColWidth(14, 150);
                    GrdCustVsMon.set_ColWidth(15, 100);
                    GrdCustVsMon.set_ColWidth(16, 150);

                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdCustVsMon.Rows = GrdCustVsMon.Rows + 1;
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 0] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd-MM-yyyy");
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 2] = dtM.Rows[i]["InvoiceType"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 3] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 4] = dtM.Rows[i]["Category"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 5] = dtM.Rows[i]["SalesAmount"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 6] = dtM.Rows[i]["Packing"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 7] = dtM.Rows[i]["Cenvat"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 8] = "0.00";
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 9] = "0.00";
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 10] = dtM.Rows[i]["Vat5"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 11] = dtM.Rows[i]["Vat145"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 12] = dtM.Rows[i]["TCS"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 13] = dtM.Rows[i]["CST2"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 14] = dtM.Rows[i]["FreightAmount"].ToString();
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 15] = "";
                        GrdCustVsMon[GrdCustVsMon.Rows - 1, 16] = dtM.Rows[i]["TotalAmount"].ToString();
                        j++;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Please Select Location");
                    return;
                }
                else
                {
                    TallyLoadReport();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdCustVsMon.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdCustVsMon.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdCustVsMon.PrintGrid("Invoice",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void CustomerVsMonthRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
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

        private void CustomerVsMonthRpt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CustomerVsMonthRpt_Load(object sender, EventArgs e)
        {           
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }         
            LblSchMon.Visible = true;
        }
    }
}
