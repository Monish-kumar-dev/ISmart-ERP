using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmPartSalesRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt=new DataTable();
        Blayer BL = new Blayer();
        public FrmPartSalesRpt()
        {
            InitializeComponent();
        }

       
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                            TxtLocationCode.Text = FrmView.listvar;
                            TxtlocationName.Text = FrmView.ListSubVar;
                            break;
                    case "CustomerCode":
                            TxtCustCode.Text = FrmView.listvar;
                            TxtCustName.Text = FrmView.ListSubVar;
                            break;

                    case "CustomerCodeNew":
                            TxtCustCode.Text = FrmView.listvar;
                            TxtCustName.Text = FrmView.ListSubVar;
                            break;

                    case "PartCode":
                            TxtPartCode.Text = FrmView.listvar;
                            TxtPartName.Text = FrmView.ListSubVar;
                            break;


                    case "PartCodeNew":
                            TxtPartCode.Text = FrmView.listvar;
                            TxtPartName.Text = FrmView.ListSubVar;
                            break;
                }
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
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "CustomerCode":
                        string string4 = "select  distinct a.CustomerCode,a.CustomerName from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo ";
                        if (TxtLocationCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }
                        if (TxtPartCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.PartCode=" + "'" + TxtPartCode.Text + "'";
                            }
                        SW.SWComSearch(string4, "CustomerCode", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          break;


                    case "CustomerCodeNew":
                          string string7 = " select  distinct CustomerCode,CustomerName from tbl_Exportinvhd  where  1=1";
                          if (TxtLocationCode.Text != "")
                          {
                              string7 = string7 + "and" + " " + "LocationCode=" + "'" + TxtLocationCode.Text + "'";
                          }
                          if (TxtPartCode.Text != "")
                          {
                              string7 = string7 + "and" + " " + "CustomerCode=" + "'" + TxtPartCode.Text + "'";
                          }
                          SW.SWComSearch(string7, "CustomerCodeNew", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          break;


                    case "PartCode":
                          string string5 = "select distinct b.PartCode,b.PartName,c.CustomerPartNo from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b,Tbl_ItemHd c where a.InvoiceNo=b.InvoiceNo and b.PartCode=c.ItemCode ";
                          if (TxtLocationCode.Text != "")
                          {
                              string5 = string5 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                          }
                          if (TxtCustCode.Text != "")
                          {
                              string5 = string5 + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                          }
                        SW.SWComSearch(string5, "PartCode", "b.PartCode", "b.PartName", this, "where", "Part Code", "Part Name", "", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "PartCodeNew":
                        string string8 = "select distinct a.PartNo,a.PartName from tbl_Exportinvdt a,Tbl_Exportinvhd b  where a.ExportInvoiceNo=b.ExportInvoiceNo";
                        if (TxtLocationCode.Text != "")
                        {
                            string8 = string8 + " and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtCustCode.Text != "")
                        {
                            string8 = string8 + " and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                        }
                        SW.SWComSearch(string8, "PartCodeNew", "a.PartNo", "a.PartName", this, "where", "Part No", "Part Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            Dt.Rows.Clear();
            GrdPOFlx.DataSource = null;
            if (TxtLocationCode.Text != "")
            {
                if (CmbSales.Text == "Domestic")
                {
                    Dt = BL.Partsalesrpt(TxtLocationCode.Text, "BtnProcess", TxtCustCode.Text, TxtPartCode.Text, CmpItemType.Text, TxtFrom.Text, TxtTo.Text);
                }
                else
                {
                    Dt = BL.Partsalesrpt(TxtLocationCode.Text, "BtnNew", TxtCustCode.Text, TxtPartCode.Text, CmpItemType.Text, TxtFrom.Text, TxtTo.Text);
                }
                if (Dt.Rows.Count > 0)
                {
                    GrdPOFlx.DataSource = Dt;
                    GrdPOFlx.AutoSizeCols();
                    SW.SWRowHeaderNoComp(GrdPOFlx);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                }
            }
            else
            {
                MessageBox.Show("Please Select the Location Code", SW.strCompanyName);
                return;
            }
         }
        private void Btnrefresh_Click(object sender, EventArgs e)
        {
          
            Dt.Rows.Clear();
            GrdPOFlx.Clear();
            GrdPOFlx.DataSource = null; 
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocationCode.Text = "";
            TxtlocationName.Text = "";
            TxtLocationCode.Clear();
            TxtlocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtPartCode.Clear();
            TxtPartName.Clear();
            CmpItemType.SelectedIndex = -1;
            CmbSales.Text = "Domestic";
          
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {

            if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Please Process a type to Export Excel");
                }
                else
                {
                    SaveFileDialog sfd = new SaveFileDialog();
                    sfd.Filter = "Excel (*.xls)|*.xls";
                    if (sfd.ShowDialog() == DialogResult.OK)
                    {
                        GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                        System.Diagnostics.Process.Start(sfd.FileName);
                    }
                }
            
        }

        private void Cmbtype_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void FrmPartSalesRpt_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbSales.Text = "Domestic";
        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void lbls3_Click(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
            FrmV.ShowDialog(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHelpSpec.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelpSpec.Visible = false;
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
              
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
        
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (CmbSales.Text == "Domestic")
                {
                    Callsearch("CustomerCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    Callsearch("CustomerCodeNew");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                MessageBox.Show("Location Code Is must",SW.strCompanyName);
            }

        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSales.Text == "Domestic")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustomerCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else 
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustomerCodeNew");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSales.Text == "Domestic")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CustomerCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CustomerCodeNew");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (CmbSales.Text == "Domestic")
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    Callsearch("PartCodeNew");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                    FrmV.ShowDialog(this);
                }
            }

            else
            {
                MessageBox.Show("Location Code Is must", SW.strCompanyName);
            }
        }

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSales.Text == "Domestic")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PartCodeNew");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSales.Text == "Domestic")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("PartCodeNew");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSalesRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void CmbSales_SelectedIndexChanged(object sender, EventArgs e)
        {
              TxtCustCode.Clear();
              TxtCustName.Clear();
              TxtPartCode.Clear();
              TxtPartName.Clear();
              TxtLocationCode.Clear();
              TxtlocationName.Clear();
              GrdPOFlx.DataSource = null;
        }
    }
}

