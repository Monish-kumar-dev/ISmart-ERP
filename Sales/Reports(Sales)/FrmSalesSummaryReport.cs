using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmSalesSummaryReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult, TmpInc;
        int IntIncNo;
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        public FrmSalesSummaryReport()
        {
            InitializeComponent();
        }
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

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
            base.WndProc(ref m);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSalesSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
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

                    case "Uom":
                        TxtUomCode.Text = FrmView.listvar;
                        TxtUomName.Text = FrmView.ListSubVar;
                        break;
                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "Tariff":
                        TxtTariffCode.Text = FrmView.listvar;
                        TxtTariffName.Text = FrmView.ListSubVar;
                        break;

                    case "MainGroup":
                        TxtMainGroupCode.Text = FrmView.listvar;
                        TxtMainGroupName.Text = FrmView.ListSubVar;
                        break;
                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Currency":
                        TxtCurrencyCode.Text = FrmView.listvar;
                        TxtCurrencyName.Text = FrmView.ListSubVar;
                        break;
                    case "CustomerGroup":
                        TxtCustGpcode.Text = FrmView.listvar;
                        TxtCustGpName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "Location")
                            {
                                string str = "select distinct a.LocationCode,a.LocationName from Tbl_Location a where 1=1 ";
                                SW.SWComSearch(str, "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Uom":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "UOM")
                            {
                                string str = "select distinct a.UOMCode,a.UOMName from Tbl_UOM a where 1=1 ";
                                SW.SWComSearch(str, "Uom", "a.UOMCode", "a.UOMName", this, "where", "UOM Code", "UOM Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "MainGroup":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "Customer Vs Item Mapping")
                            {
                                string str = "select distinct a.MainGroup,b.MainGroupName from Tbl_CustItemDt A,Tbl_MainGroup B where a.MainGroup=b.MainGroupCode ";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                SW.SWComSearch(str, "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;

                    case "Customer":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "Customer")
                            {
                                string str = "Select Distinct a.CustomerCode,a.CustomerName from Tbl_CustomerHt A  where 1=1 ";
                                
                                SW.SWComSearch(str, "Customer", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbSalesSummary.Text == "Customer Vs Item Mapping")
                            {
                                string str = "select distinct a.CustomerCode,b.CustomerName from [Tbl_CustItemDt] A,Tbl_CustomerHt B where a.CustomerCode=b.CustomerCode ";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbSalesSummary.Text == "Customer Group Master")
                            {
                                string str = "select distinct a.CustomerCode,b.CustomerName from Tbl_CustomerGroupMaster A,Tbl_CustomerHt B where a.CustomerCode=b.CustomerCode ";
                                if (TxtCustGpcode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.CustomerGroupCode=" + "'" + TxtCustGpcode.Text + "'";
                                }

                                SW.SWComSearch(str, "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Tariff":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "HSN-SAC")
                            {
                                string str = "select distinct a.TariffCode,a.TariffName from Tbl_Tariff a where 1=1 ";
                                SW.SWComSearch(str, "Tariff", "a.TariffCode", "a.TariffName", this, "where", "Tariff/HSN No", "Tariff/HSN Description", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Currency":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "Currency")
                            {
                                string str = "select distinct a.CurrencyCode,a.CurrencyName from Tbl_CurrencyMaster a where 1=1 "; 
                                SW.SWComSearch(str, "Currency", "a.CurrencyCode", "a.CurrencyName", this, "where", "Currency Code", "Currency Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "CustomerGroup":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "Customer Group Master")
                            {
                                string str = "select distinct a.CustomerGroupCode,a.CustomerGroupName from Tbl_CustomerGroupMaster a ,Tbl_CustomerHt B where 1=1 ";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                SW.SWComSearch(str, "CustomerGroup", "a.CustomerGroupCode", "a.CustomerGroupName", this, "where", "Customer Group Code", "Customer Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Item":
                        if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
                        {
                            if (CmbSalesSummary.Text == "Customer Vs Item Mapping")
                            {
                                string str = "select distinct a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_CustItemDt a where 1=1 ";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }


                                SW.SWComSearch(str, "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                 
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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
        public void LoadReport()
        {
            if (CmbSalesSummary.Text != "" && CmbSalesSummary.Text != null)
            {
                if (CmbSalesSummary.Text == "Location")
                {
                    GrdSalesSummary.Rows.Count = 1;
                    GrdSalesSummary.Cols.Count = 21;
                    GrdSalesSummary[0, 1] = "Location Code";
                    GrdSalesSummary[0, 2] = "Location Name";
                    GrdSalesSummary[0, 3] = "UserId";
                    GrdSalesSummary[0, 4] = "EntryDate";
                    GrdSalesSummary[0, 5] = "Short Name";
                    GrdSalesSummary[0, 6] = "Cost Category";
                    GrdSalesSummary[0, 7] = "State Code";
                    GrdSalesSummary[0, 8] = "Location ShortName";
                    GrdSalesSummary[0, 9] = "State Name";
                    GrdSalesSummary[0, 10] = "Office Address1";
                    GrdSalesSummary[0, 11] = "Office Address2";
                    GrdSalesSummary[0, 12] = "City";
                    GrdSalesSummary[0, 13] = "Country";
                    GrdSalesSummary[0, 14] = "PinCode";
                    GrdSalesSummary[0, 15] = "Office Phone";
                    GrdSalesSummary[0, 16] = "Contact Person";
                    GrdSalesSummary[0, 17] = "Comition Rate";
                    GrdSalesSummary[0, 18] = "Range Address";
                    GrdSalesSummary[0, 19] = "PLA No";
                    GrdSalesSummary[0, 20] = "CIN NO ";
                    CellStyle cs = GrdSalesSummary.Styles.Add("First");
                    cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                    GrdSalesSummary.Rows[0].Style = cs;
                    GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    DtDatas = BL.SelectSalesSummaryReport(TxtLocationCode.Text, "", "", "", "", "", "", "", CmbSalesSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["LocationName"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdSalesSummary[i + 1, 4] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdSalesSummary[i + 1, 5] = DtDatas.Rows[i]["ShortName"].ToString();
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["CostCategory"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["StateCode"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["LocationShortName"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["StateName"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["OfficeAddress1"].ToString();
                            GrdSalesSummary[i + 1, 11] = DtDatas.Rows[i]["OfficeAddress2"].ToString();
                            GrdSalesSummary[i + 1, 12] = DtDatas.Rows[i]["City"].ToString();
                            GrdSalesSummary[i + 1, 13] = DtDatas.Rows[i]["Country"].ToString();
                            GrdSalesSummary[i + 1, 14] = DtDatas.Rows[i]["PinCode"].ToString();
                            GrdSalesSummary[i + 1, 15] = DtDatas.Rows[i]["OfficePhone"].ToString();
                            GrdSalesSummary[i + 1, 16] = DtDatas.Rows[i]["ContactPerson"].ToString();
                            GrdSalesSummary[i + 1, 17] = DtDatas.Rows[i]["ComitionRate"].ToString();
                            GrdSalesSummary[i + 1, 18] = DtDatas.Rows[i]["RangeAddress"].ToString();
                            GrdSalesSummary[i + 1, 19] = DtDatas.Rows[i]["PLANo"].ToString();
                            GrdSalesSummary[i + 1, 20] = DtDatas.Rows[i]["CINNO"].ToString();
                        
                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                }
                if (CmbSalesSummary.Text == "Customer")
                {
                    GrdSalesSummary.Rows.Count = 1;
                    GrdSalesSummary.Cols.Count = 23;
                    GrdSalesSummary[0, 1] = "Customer Code";
                    GrdSalesSummary[0, 2] = "Customer Name";
                    GrdSalesSummary[0, 3] = "Office Address1";
                    GrdSalesSummary[0, 4] = "Office Address2";
                    GrdSalesSummary[0, 5] = "City";
                    GrdSalesSummary[0, 6] = "State";
                    GrdSalesSummary[0, 7] = "Country";
                    GrdSalesSummary[0, 8] = "PinCode";
                    GrdSalesSummary[0, 9] = "Vendor Code";
                    GrdSalesSummary[0, 10] = "Credit Day";
                    GrdSalesSummary[0, 11] = "GST No";
                    GrdSalesSummary[0, 12] = "Cst No";
                    GrdSalesSummary[0, 13] = "ECC No";
                    GrdSalesSummary[0, 14] = "TIN No";
                    GrdSalesSummary[0, 15] = "Pan No";
                    GrdSalesSummary[0, 16] = "Service Tax  No";
                    GrdSalesSummary[0, 17] = "Customer Type";
                    GrdSalesSummary[0, 18] = "Lock Customer";
                    GrdSalesSummary[0, 19] = "Manufacture Type";
                    GrdSalesSummary[0, 20] = "Customer Status";
                    GrdSalesSummary[0, 21] = "Payment Mode";
                    GrdSalesSummary[0, 22] = "AccountNo";
                    CellStyle cs = GrdSalesSummary.Styles.Add("First");
                    cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                    GrdSalesSummary.Rows[0].Style = cs;
                    GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    DtDatas = BL.SelectSalesSummaryReport("",TxtCustCode.Text, "", "","", "", "", "", CmbSalesSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["CustomerCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["CustomerName"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["OfficeAddress1"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["OfficeAddress2"].ToString();
                            GrdSalesSummary[i + 1, 5] = DtDatas.Rows[i]["City"].ToString();
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["State"].ToString();
                            GrdSalesSummary[i + 1, 7] = DtDatas.Rows[i]["Country"].ToString();
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["PinCode"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["VendorCode"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["CreditDay"].ToString();

                            GrdSalesSummary[i + 1, 11] = DtDatas.Rows[i]["GstInNo"].ToString();

                            GrdSalesSummary[i + 1, 12] = DtDatas.Rows[i]["CstNo"].ToString();
                            GrdSalesSummary[i + 1, 13] = DtDatas.Rows[i]["EccNo"].ToString();
                            GrdSalesSummary[i + 1, 14] = DtDatas.Rows[i]["TinNo"].ToString();
                            GrdSalesSummary[i + 1, 15] = DtDatas.Rows[i]["PanNo"].ToString();
                            GrdSalesSummary[i + 1, 16] = DtDatas.Rows[i]["ServiceTaxNo"].ToString();
                            GrdSalesSummary[i + 1, 17] = DtDatas.Rows[i]["CustomerType"].ToString();
                            GrdSalesSummary[i + 1, 18] = DtDatas.Rows[i]["Lockcustomer"].ToString();
                            GrdSalesSummary[i + 1, 19] = DtDatas.Rows[i]["ManufactureType"].ToString();
                            GrdSalesSummary[i + 1, 20] = DtDatas.Rows[i]["CustomerStatus"].ToString();
                            GrdSalesSummary[i + 1, 21] = DtDatas.Rows[i]["PaymentMode"].ToString();
                            GrdSalesSummary[i + 1, 22] = DtDatas.Rows[i]["AccountNo"].ToString();


                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                }
                if (CmbSalesSummary.Text == "UOM")
                {
                    GrdSalesSummary.Rows.Count = 1;
                    GrdSalesSummary.Cols.Count = 5;
                    GrdSalesSummary[0, 1] = "UOM Code";
                    GrdSalesSummary[0, 2] = "UOM Name";
                    GrdSalesSummary[0, 3] = "UserId";
                    GrdSalesSummary[0, 4] = "EntryDate";
                    CellStyle cs = GrdSalesSummary.Styles.Add("First");
                    cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                    GrdSalesSummary.Rows[0].Style = cs;
                    GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectSalesSummaryReport("","",TxtUomCode.Text,"","","","","", CmbSalesSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["UOMCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["UOMName"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdSalesSummary[i + 1, 4] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                }
                if (CmbSalesSummary.Text == "Currency")
                {
                    GrdSalesSummary.Rows.Count = 1;
                    GrdSalesSummary.Cols.Count = 6;
                    GrdSalesSummary[0, 1] = "Currency Code";
                    GrdSalesSummary[0, 2] = "Currency Name";
                    GrdSalesSummary[0, 3] = "Currency Value";
                    GrdSalesSummary[0, 4] = "UserID";
                    GrdSalesSummary[0, 5] = "EntryDate";

                    CellStyle cs = GrdSalesSummary.Styles.Add("First");
                    cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                    GrdSalesSummary.Rows[0].Style = cs;
                    GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectSalesSummaryReport("","","",TxtCurrencyCode.Text,"","","","",CmbSalesSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["CurrencyCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["CurrencyName"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["CurrencyValue"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdSalesSummary[i + 1, 5] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                }
                if (CmbSalesSummary.Text == "Customer Vs Item Mapping")
                {
                    GrdSalesSummary.Rows.Count = 1;
                    GrdSalesSummary.Cols.Count = 13;
                    GrdSalesSummary[0, 1] = "Customer Code";
                    GrdSalesSummary[0, 2] = "Customer Name";
                    GrdSalesSummary[0, 3] = "Item Code";
                    GrdSalesSummary[0, 4] = "Item Name";
                    GrdSalesSummary[0, 5] = "Customer PartNo";
                    GrdSalesSummary[0, 6] = "UserId";
                    GrdSalesSummary[0, 7] = "EntryDate";
                    GrdSalesSummary[0, 8] = "Rate";
                    GrdSalesSummary[0, 9] = "Main Group Code";
                    GrdSalesSummary[0, 10] = "Main Group Name";
                    GrdSalesSummary[0, 11] = "Drawing No";
                    GrdSalesSummary[0, 12] = "Lead Time";
                    CellStyle cs = GrdSalesSummary.Styles.Add("First");
                    cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                    GrdSalesSummary.Rows[0].Style = cs;
                    GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectSalesSummaryReport("", TxtCustCode.Text,"","","","",TxtItemCode.Text,TxtMainGroupCode.Text, CmbSalesSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["CustomerCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["CustomerName"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdSalesSummary[i + 1, 5] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdSalesSummary[i + 1, 6] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdSalesSummary[i + 1, 7] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdSalesSummary[i + 1, 8] = DtDatas.Rows[i]["Rate"].ToString();
                            GrdSalesSummary[i + 1, 9] = DtDatas.Rows[i]["MainGroup"].ToString();
                            GrdSalesSummary[i + 1, 10] = DtDatas.Rows[i]["MainGroupName"].ToString();
                            GrdSalesSummary[i + 1, 11] = DtDatas.Rows[i]["DrawingNo"].ToString();
                            GrdSalesSummary[i + 1, 12] = DtDatas.Rows[i]["LeadTime"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                }
                if (CmbSalesSummary.Text == "HSN-SAC")
                {
                    GrdSalesSummary.Rows.Count = 1;
                    GrdSalesSummary.Cols.Count = 5;
                    GrdSalesSummary[0, 1] = "HSN Code";
                    GrdSalesSummary[0, 2] = "HSN Description";
                    GrdSalesSummary[0, 3] = "UserId";
                    GrdSalesSummary[0, 4] = "EntryDate";
                    CellStyle cs = GrdSalesSummary.Styles.Add("First");
                    cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                    GrdSalesSummary.Rows[0].Style = cs;
                    GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectSalesSummaryReport("","","","",TxtTariffCode.Text,"","","", CmbSalesSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["TariffCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["TariffName"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdSalesSummary[i + 1, 4] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                }
                if (CmbSalesSummary.Text == "Customer Group Master")
                {
                    GrdSalesSummary.Rows.Count = 1;
                    GrdSalesSummary.Cols.Count = 6;
                    GrdSalesSummary[0, 1] = "Customer Group Code";
                    GrdSalesSummary[0, 2] = "Customer Group Name";
                    GrdSalesSummary[0, 3] = "Customer Code";
                    GrdSalesSummary[0, 4] = "UserId";
                    GrdSalesSummary[0, 5] = "EntryDate";
                    CellStyle cs = GrdSalesSummary.Styles.Add("First");
                    cs.Font = new Font(GrdSalesSummary.Font, FontStyle.Bold);
                    GrdSalesSummary.Rows[0].Style = cs;
                    GrdSalesSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectSalesSummaryReport("",TxtCustCode.Text,"","","",TxtCustGpcode.Text,"","", CmbSalesSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdSalesSummary.Rows.Add();
                            GrdSalesSummary[i + 1, 1] = DtDatas.Rows[i]["CustomerGroupCode"].ToString();
                            GrdSalesSummary[i + 1, 2] = DtDatas.Rows[i]["CustomerGroupName"].ToString();
                            GrdSalesSummary[i + 1, 3] = DtDatas.Rows[i]["CustomerCode"].ToString();
                            GrdSalesSummary[i + 1, 4] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdSalesSummary[i + 1, 5] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                        SW.SWRowHeaderNocomp(GrdSalesSummary);
                        GrdSalesSummary.AutoSizeCols();
                    }
                }
            }
        }
        private void TxLocationCode_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void TxLocationCode_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbSalesSummary.Text != "")
            {
                LoadReport();

            }
            else
            {
                MessageBox.Show("Please Select Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            } 
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtUomCode.Clear();
            TxtUomName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtTariffCode.Clear();
            TxtTariffName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtMainGroupCode.Clear();
            TxtMainGroupName.Clear();
            TxtCurrencyCode.Clear();
            TxtCurrencyName.Clear();
            TxtCustGpcode.Clear();
            TxtCustGpName.Clear();
            CmbSalesSummary.SelectedIndex = -1;
            GrdSalesSummary.Rows.Count = 1;
        }

        private void TxtUomCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("Uom");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtUomCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Uom");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUomCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Uom");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtUomCode_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void TxtUomCode_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtTariffCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("Tariff");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtTariffCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Tariff");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTariffCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Tariff");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtTariffCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtTariffCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            label10.Visible = false;
        }

        private void TxtMainGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MainGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMainGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMainGroupCode_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
        }

        private void TxtMainGroupCode_Leave(object sender, EventArgs e)
        {
            label12.Visible = false;
        }

        private void TxtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("Currency");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtCurrencyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Currency");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrencyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Currency");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtCurrencyCode_Enter(object sender, EventArgs e)
        {
            label14.Visible = true;
        }

        private void TxtCurrencyCode_Leave(object sender, EventArgs e)
        {
            label14.Visible = false;
        }

        private void TxtCustGpcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    Callsearch("CustomerGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtCustGpcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CustomerGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtCustGpcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbSalesSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("CustomerGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesSummary");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustGpcode_Enter(object sender, EventArgs e)
        {
            label16.Visible = true;
        }

        private void TxtCustGpcode_Leave(object sender, EventArgs e)
        {

            label16.Visible = false; ;
        }

        private void CmbSalesSummary_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdSalesSummary.Rows.Count = 0;
            GrdSalesSummary.Rows.Count = 1;
            GrdSalesSummary.Rows.Fixed = 1;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtCustGpcode.Clear();
            TxtCustGpName.Clear();
            TxtCurrencyCode.Clear();
            TxtCurrencyName.Clear();
            TxtMainGroupCode.Clear();
            TxtMainGroupName.Clear();
            TxtUomCode.Clear();
            TxtUomName.Clear();
            TxtTariffCode.Clear();
            TxtTariffName.Clear();
           
         
            if (CmbSalesSummary.Text == "Location")
            {
                TxtLocationCode.Visible = true;
                TxtLocationName.Visible = true;
                label2.Visible = true;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtCustGpcode.Visible = false;
                TxtCustGpName.Visible = false;
                label17.Visible = false;
                TxtUomCode.Visible = false;
                TxtUomName.Visible = false;
                label5.Visible = false;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
                label7.Visible = false;
                TxtTariffCode.Visible = false;
                TxtTariffName.Visible = false;
                label9.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label13.Visible = false;
                TxtCurrencyCode.Visible = false;
                TxtCurrencyName.Visible = false;
                label15.Visible = false;
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                
            }
            if (CmbSalesSummary.Text == "Customer")
            {

                TxtLocationCode.Visible = false;
                TxtLocationName.Visible = false;
                label2.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtCustGpcode.Visible = false;
                TxtCustGpName.Visible = false;
                label17.Visible = false;
                TxtUomCode.Visible = false;
                TxtUomName.Visible = false;
                label5.Visible = false;
                TxtCustCode.Visible = true;
                TxtCustName.Visible = true;
                label7.Visible = true;
                TxtTariffCode.Visible = false;
                TxtTariffName.Visible = false;
                label9.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label13.Visible = false;
                TxtCurrencyCode.Visible = false;
                TxtCurrencyName.Visible = false;
                label15.Visible = false;
                TxtCustCode.Clear();
                TxtCustName.Clear();

                
            }
            if (CmbSalesSummary.Text == "UOM")
            {

                TxtLocationCode.Visible = false;
                TxtLocationName.Visible = false;
                label2.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtCustGpcode.Visible = false;
                TxtCustGpName.Visible = false;
                label17.Visible = false;
                TxtUomCode.Visible = true;
                TxtUomName.Visible = true;
                label5.Visible = true;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
                label7.Visible = false;
                TxtTariffCode.Visible = false;
                TxtTariffName.Visible = false;
                label9.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label13.Visible = false;
                TxtCurrencyCode.Visible = false;
                TxtCurrencyName.Visible = false;
                label15.Visible = false;
                TxtUomCode.Clear();
                TxtUomName.Clear();
                
            }
            if (CmbSalesSummary.Text == "Currency")
            {

                TxtLocationCode.Visible = false;
                TxtLocationName.Visible = false;
                label2.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtCustGpcode.Visible = false;
                TxtCustGpName.Visible = false;
                label17.Visible = false;
                TxtUomCode.Visible = false;
                TxtUomName.Visible = false;
                label5.Visible = false;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
                label7.Visible = false;
                TxtTariffCode.Visible = false;
                TxtTariffName.Visible = false;
                label9.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label13.Visible = false;
                TxtCurrencyCode.Visible = true;
                TxtCurrencyName.Visible = true;
                label15.Visible = true;
                TxtCurrencyCode.Clear();
                TxtCurrencyName.Clear();
                
            }
            if (CmbSalesSummary.Text == "HSN-SAC")
            {

                TxtLocationCode.Visible = false;
                TxtLocationName.Visible = false;
                label2.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtCustGpcode.Visible = false;
                TxtCustGpName.Visible = false;
                label17.Visible = false;
                TxtUomCode.Visible = false;
                TxtUomName.Visible = false;
                label5.Visible = false;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
                label7.Visible = false;
                TxtTariffCode.Visible = true;
                TxtTariffName.Visible = true;
                label9.Visible = true;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label13.Visible = false;
                TxtCurrencyCode.Visible = false;
                TxtCurrencyName.Visible = false;
                label15.Visible = false;
                TxtTariffCode.Clear();
                TxtTariffName.Clear();
                
            }
            if (CmbSalesSummary.Text == "Customer Vs Item Mapping")
            {

                TxtLocationCode.Visible = false;
                TxtLocationName.Visible = false;
                label2.Visible = false;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label11.Visible = true;
                TxtCustGpcode.Visible = false;
                TxtCustGpName.Visible = false;
                label17.Visible = false;
                TxtUomCode.Visible = false;
                TxtUomName.Visible = false;
                label5.Visible = false;
                TxtCustCode.Visible = true;
                TxtCustName.Visible = true;
                label7.Visible = true;
                TxtTariffCode.Visible = false;
                TxtTariffName.Visible = false;
                label9.Visible = false;
                TxtMainGroupCode.Visible = true;
                TxtMainGroupName.Visible = true;
                label13.Visible = true;
                TxtCurrencyCode.Visible = false;
                TxtCurrencyName.Visible = false;
                label15.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                TxtMainGroupCode.Clear();
                TxtMainGroupName.Clear();
                
            }
            if (CmbSalesSummary.Text == "Customer Group Master")
            {

                TxtLocationCode.Visible = false;
                TxtLocationName.Visible = false;
                label2.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtCustGpcode.Visible = true;
                TxtCustGpName.Visible = true;
                label17.Visible = true;
                TxtUomCode.Visible = false;
                TxtUomName.Visible = false;
                label5.Visible = false;
                TxtCustCode.Visible = true;
                TxtCustName.Visible = true;
                label7.Visible = true;
                TxtTariffCode.Visible = false;
                TxtTariffName.Visible = false;
                label9.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label13.Visible = false;
                TxtCurrencyCode.Visible = false;
                TxtCurrencyName.Visible = false;
                label15.Visible = false;
                TxtCustGpcode.Clear();
                TxtCustGpName.Clear();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                
            }
        }

        private void FrmSalesSummaryReport_FormClosing(object sender, FormClosingEventArgs e)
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


    }
}