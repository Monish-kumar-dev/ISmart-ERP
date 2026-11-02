using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Text.RegularExpressions;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;


namespace SWOT_MFG
{
    public partial class FrmPurchaseBillEntryReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction ;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataRow DRow = null;
        DataTable DtAllocate = new DataTable();
        public FrmPurchaseBillEntryReport()
        {        
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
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

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Acccode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Acccode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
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

        private void TxtAccCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Acccode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SPartyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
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

        private void TxtSPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSVocherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SVocherNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSVocherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SVocherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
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

        private void TxtSVocherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SVocherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SGRNType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SGRNType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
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

        private void TxtSGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SGRNType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBillNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SBillNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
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

        private void TxtSBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillEntryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPurchaseBillEntryReport_Load(object sender, EventArgs e)
        {
            try
            {
                //GrdPurchaseBillEntry.Rows.Count = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                CmbSGRNType.Text="With GRN";
                TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                DataTable DSLoad = new DataTable();
                DSLoad = BL.SelectPurchaseBillSummary(TxtSVocherNo.Text, txtSLocationCode.Text, TxtSGRNNo.Text, TxtSBillNo.Text, TxtAccCode.Text, CmbSGRNType.Text, TxtSPartyCode.Text, TxtFrom.Text, TxtTo.Text, "PLType", DtAllocate);
                if (DSLoad.Rows.Count > 0)
                {
                    for (int a = 0; a < DSLoad.Rows.Count; a++)
                    {
                        ChkProductList.Items.Add(DSLoad.Rows[a]["PLType"].ToString());
                    }
                }
                chkALLCate.Checked = true;
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPurchaseBillEntryReport_FormClosing(object sender, FormClosingEventArgs e)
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "SLocation":

                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str = "select distinct a.LocationCode,b.LocationName From Tbl_PurchaseBillHd a,Tbl_Location b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillAccountDt d where a.LocationCode=b.LocationCode and a.VoucherNo=c.VoucherNo and a.VoucherNo=d.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "")
                        {
                            str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str = str + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "")
                        {
                            str = str + "and" + " " + "c.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "")
                        {
                            str = str + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str = str + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str = str + "and" + " " + "d.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }

                        SW.SWComSearch(str, "SLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        string str = "select distinct a.LocationCode,b.LocationName From Tbl_PurchaseBillHd a,Tbl_Location b,Tbl_PurchaseBillAccountDt c where a.VoucherNo=c.VoucherNo and a.LocationCode=b.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "")
                        {
                            str = str + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str = str + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str = str + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtSBillNo.Text != "")
                        {
                            str = str + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str = str + "and" + " " + "c.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }

                        SW.SWComSearch(str, "SLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    break;

                case "SVocherNo":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str1 = "select distinct a.VoucherNo,a.VoucherDate from Tbl_PurchaseBillHd a,Tbl_PurchaseBillGrnDt b,Tbl_PurchaseBillAccountDt c where a.VoucherNo=b.VoucherNo and a.VoucherNo=c.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (txtSLocationCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }
                        SW.SWComSearch(str1, "SVocherNo", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else
                    {
                        string str1 = "select distinct a.VoucherNo,a.VoucherDate from Tbl_PurchaseBillHd a,Tbl_PurchaseBillAccountDt b where a.VoucherNo=b.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (txtSLocationCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtSBillNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "SVocherNo", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");



                    }
                    break;


                case "SPartyCode":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str2 = "select distinct a.PartyCode,a.PartyName from Tbl_PurchaseBillHd a,Tbl_PurchaseBillGrnDt b,Tbl_PurchaseBillAccountDt c where a.VoucherNo=b.VoucherNo and a.VoucherNo=c.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "c.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }
                        SW.SWComSearch(str2, "SPartyCode", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    }
                    else
                    {
                        string str2 = "select distinct a.PartyCode,a.PartyName from Tbl_PurchaseBillHd a,Tbl_PurchaseBillAccountDt b  where a.VoucherNo=b.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtSBillNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }
                        SW.SWComSearch(str2, "SPartyCode", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    break;

                case "SGRNType":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str3 = " Select distinct c.GrnNo From Tbl_PurchaseBillHd a,Tbl_PurchaseBillAccountDt b,Tbl_PurchaseBillGrnDt c where a.VoucherNo=b.VoucherNo and a.VoucherNo=c.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSBillNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "b.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }
                        SW.SWComSearch(str3, "SGRNType", "c.GrnNo", "", this, "where", "Grn No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "SBillNo":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str4 = "select distinct a.BillNo,a.BillDate from Tbl_PurchaseBillHd a,Tbl_PurchaseBillGrnDt b,Tbl_PurchaseBillAccountDt c where a.VoucherNo=b.VoucherNo and a.VoucherNo=c.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "b.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "c.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }
                        SW.SWComSearch(str4, "SBillNo", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        string str4 = "select distinct a.BillNo,a.BillDate from Tbl_PurchaseBillHd a,Tbl_PurchaseBillAccountDt b where a.VoucherNo=b.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        if (TxtAccCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "b.AccountCode=" + "'" + TxtAccCode.Text + "'";
                        }

                        SW.SWComSearch(str4, "SBillNo", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    break;

                case "Acccode":
                    if (CmbSGRNType.Text == "With GRN")
                    {
                        string str4 = " Select distinct b.AccountCode,b.AccountName From Tbl_PurchaseBillHd a,Tbl_PurchaseBillAccountDt b,Tbl_PurchaseBillGrnDt c where a.VoucherNo=b.VoucherNo and a.VoucherNo=c.VoucherNo and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (TxtSGRNNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "c.GrnNo=" + "'" + TxtSGRNNo.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }
                        SW.SWComSearch(str4, "Acccode", " b.AccountCode", "b.AccountName", this, "where", "Account Code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        string str4 = "  Select distinct b.AccountCode,b.AccountName From Tbl_PurchaseBillHd a,Tbl_PurchaseBillAccountDt b where a.VoucherNo=b.VoucherNo  and a.AccountYear='" + SW.AccountYear() + "' and a.VoucherDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtSLocationCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSVocherNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (TxtSPartyCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartyCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (CmbSGRNType.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.GrnType=" + "'" + CmbSGRNType.Text + "'";
                        }

                        SW.SWComSearch(str4, "Acccode", "b.AccountCode", "b.AccountName", this, "where", "Account Code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SLocation":
                    txtSLocationCode.Text = FrmView.listvar;
                    txtSLocationName.Text = FrmView.ListSubVar;
                    break;

                case "SVocherNo":
                    TxtSVocherNo.Text = FrmView.listvar;
                    break;


                case "SBillNo":
                    TxtSBillNo.Text = FrmView.listvar;
                    break;
                case "SPartyCode":
                    TxtSPartyCode.Text = FrmView.listvar;
                    TxtSPartyName.Text = FrmView.ListSubVar;
                    break;
                case "Acccode":
                    TxtAccCode.Text = FrmView.listvar;
                    TxtAccName.Text = FrmView.ListSubVar;
                    break;
                case "SGRNType":
                    TxtSGRNNo.Text = FrmView.listvar;
                    break;

            }
        }

        private void BtnSProcess_Click(object sender, EventArgs e)
        {

            DtData = new DataTable();
            DRow = null;
            DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("PLType", typeof(String)));

            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    DRow = DtData.NewRow();
                    DRow["PLType"] = str;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                }
            }
            LoadReport();
        }
        public void LoadReport()
        {
            try
            {
                if (ChkDetail.Checked == false)
                {
                    GrdPurchaseBillEntry.Cols.Count = 22;
                    GrdPurchaseBillEntry.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dt = BL.SelectPurchaseBillSummary(TxtSVocherNo.Text, txtSLocationCode.Text, TxtSGRNNo.Text, TxtSBillNo.Text, TxtAccCode.Text, CmbSGRNType.Text, TxtSPartyCode.Text, TxtFrom.Text, TxtTo.Text, CmbSGRNType.Text, DtAllocate);
                    if (dt.Rows.Count > 0)
                    {
                        GrdPurchaseBillEntry.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdPurchaseBillEntry.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdPurchaseBillEntry.Tree.Column = 0;
                        ////set merging, dragging and freezing permissions
                        GrdPurchaseBillEntry.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdPurchaseBillEntry.AllowDragging = AllowDraggingEnum.Both;
                        GrdPurchaseBillEntry.AllowFreezing = AllowFreezingEnum.Both;


                        GrdPurchaseBillEntry[0, 0] = "SL No.";
                        GrdPurchaseBillEntry[0, 1] = "Voucher No";
                        GrdPurchaseBillEntry[0, 2] = "Voucher Date";
                        GrdPurchaseBillEntry[0, 3] = "Type";
                        GrdPurchaseBillEntry[0, 4] = "Party Code";
                        GrdPurchaseBillEntry[0, 5] = "Party Name";
                        GrdPurchaseBillEntry[0, 6] = "Bill No";
                        GrdPurchaseBillEntry[0, 7] = "Bill Date";
                        GrdPurchaseBillEntry[0, 8] = "Bill Amount";
                        GrdPurchaseBillEntry[0, 9] = "Bill Difference";
                        GrdPurchaseBillEntry[0, 10] = "Base Amount";
                        GrdPurchaseBillEntry[0, 11] = "Tax type";
                        GrdPurchaseBillEntry[0, 12] = "Tax Per";
                        GrdPurchaseBillEntry[0, 13] = "Tax Amount";
                        GrdPurchaseBillEntry[0, 14] = "Net Total";
                        GrdPurchaseBillEntry[0, 15] = "Round Amount";
                        GrdPurchaseBillEntry[0, 16] = "Account Code";
                        GrdPurchaseBillEntry[0, 17] = "Account Name";
                        GrdPurchaseBillEntry[0, 18] = "Account Amount";
                        GrdPurchaseBillEntry[0, 19] = "CostCentre Code";
                        GrdPurchaseBillEntry[0, 20] = "CostCentre Name";
                        GrdPurchaseBillEntry[0, 21] = "Amount";
                        //*** Level One ***//
                        int j = 0;
                        //karthi21042017
                        //Double Subtotal = 0.00, BillAmount = 0.00, TaxAmount = 0.00, Nettotal = 0.00, Roundtotal = 0.00, AccountAmount = 0.00, BillDiff = 0.00;
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            GrdPurchaseBillEntry.Rows.Add();
                            GrdPurchaseBillEntry[i, 1] = dt.Rows[j]["VoucherNo"].ToString();
                            GrdPurchaseBillEntry[i, 2] = Convert.ToDateTime(dt.Rows[j]["VoucherDate"]).ToString("dd/MM/yyyy");
                            GrdPurchaseBillEntry[i, 3] = dt.Rows[j]["GrnType"].ToString();
                            GrdPurchaseBillEntry[i, 4] = dt.Rows[j]["PartyCode"].ToString();
                            GrdPurchaseBillEntry[i, 5] = dt.Rows[j]["PartyName"].ToString();
                            GrdPurchaseBillEntry[i, 6] = dt.Rows[j]["BillNo"].ToString();
                            GrdPurchaseBillEntry[i, 7] = Convert.ToDateTime(dt.Rows[j]["BillDate"]).ToString("dd/MM/yyyy");
                            GrdPurchaseBillEntry[i, 8] = dt.Rows[j]["BillAmount"].ToString();
                            GrdPurchaseBillEntry[i, 9] = dt.Rows[j]["BillDifferentAmount"].ToString();
                            GrdPurchaseBillEntry[i, 10] = dt.Rows[j]["SubTotal"].ToString();
                            GrdPurchaseBillEntry[i, 11] = dt.Rows[j]["TaxType"].ToString();
                            GrdPurchaseBillEntry[i, 12] = dt.Rows[j]["TaxPer"].ToString();
                            GrdPurchaseBillEntry[i, 13] = dt.Rows[j]["TaxAmount"].ToString();
                            GrdPurchaseBillEntry[i, 14] = dt.Rows[j]["NetTotal"].ToString();
                            GrdPurchaseBillEntry[i, 15] = dt.Rows[j]["RoundAmount"].ToString();
                            GrdPurchaseBillEntry[i, 16] = dt.Rows[j]["AccountCode"].ToString();
                            GrdPurchaseBillEntry[i, 17] = dt.Rows[j]["AccountName"].ToString();
                            GrdPurchaseBillEntry[i, 18] = dt.Rows[j]["Debit"].ToString();
                            GrdPurchaseBillEntry[i, 19] = dt.Rows[j]["CostCenterCode"].ToString();
                            GrdPurchaseBillEntry[i, 20] = dt.Rows[j]["CostCenterName"].ToString();
                            GrdPurchaseBillEntry[i, 21] = dt.Rows[j]["Amount"].ToString();
                            //Subtotal = Subtotal + Convert.ToDouble(dt.Rows[j]["SubTotal"].ToString());
                            //BillAmount = BillAmount + Convert.ToDouble(dt.Rows[j]["BillAmount"].ToString());
                            //TaxAmount = TaxAmount + Convert.ToDouble(dt.Rows[j]["TaxAmount"].ToString());
                            //Nettotal = Nettotal + Convert.ToDouble(dt.Rows[j]["NetTotal"].ToString());
                            //Roundtotal = Roundtotal + Convert.ToDouble(dt.Rows[j]["RoundAmount"].ToString());
                            //AccountAmount = AccountAmount + Convert.ToDouble(dt.Rows[j]["Debit"].ToString());
                            //BillDiff = BillDiff + Convert.ToDouble(dt.Rows[j]["BillDifferentAmount"].ToString());
                            //GrdPurchaseBillEntry[i, 3] = dt.Rows[j]["RetQuantity"].ToString();
                            j++;
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseBillEntry);
                        GrdPurchaseBillEntry.Rows.Add();
                        //int m = 0;
                        //m = GrdPurchaseBillEntry.Rows.Count;
                        //GrdPurchaseBillEntry[m - 1, 5] = "SUB TOTAL";
                        //GrdPurchaseBillEntry[m - 1, 8] = BillAmount.ToString();
                        //GrdPurchaseBillEntry[m - 1, 9] = BillDiff.ToString();
                        //GrdPurchaseBillEntry[m - 1, 10] = Subtotal.ToString();
                        //GrdPurchaseBillEntry[m - 1, 13] = TaxAmount.ToString();
                        //GrdPurchaseBillEntry[m - 1, 14] = Nettotal.ToString();
                        //GrdPurchaseBillEntry[m - 1, 15] = Roundtotal.ToString();
                        //GrdPurchaseBillEntry[m - 1, 18] = AccountAmount.ToString();
                        ////GrdGrnSumm.Rows[0].AllowMerging = true;
                        //GrdPurchaseBillEntry.Rows[m - 1].StyleNew.BackColor = Color.LightCoral;
                        //GrdPurchaseBillEntry.Rows[m - 1].StyleNew.Font = new Font("ARIAL", 12, FontStyle.Bold);
                        GrdPurchaseBillEntry.AutoSizeCols();
                        // GrdPurchaseBillEntry.Subtotal(AggregateEnum.Clear);
                        //  for (int c = 11; c < GrdPurchaseBillEntry.Cols.Count; c++)
                        //{
                        //    GrdPurchaseBillEntry.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        //    GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                        //    GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 5, 12);
                        //    GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 5, 15);
                        //}
                        ////GrdPurchaseBillEntry.AutoSizeCols();
                        //GrdPurchaseBillEntry.Rows[0].AllowMerging = true;
                        //GrdPurchaseBillEntry.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        // //GrdPurchaseBillEntry.Tree.Sort(6, SortFlags.None, 0, 0);
                        // GrdPurchaseBillEntry.Subtotal(AggregateEnum.Clear);
                        ////for (int c = 6; c < GrdPurchaseBillEntry.Cols.Count; c++)
                        //{
                        //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, -1, 4, "Current Month");
                        //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, -1, 5, "Difference Current Month vs DecN1");
                        //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Purchasing Price Index");
                        // GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 0, 7);
                        //    //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 5, 10);
                        //    //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                        //    //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                        //    //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 5, 14);
                        //     GrdPurchaseBillEntry.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        //}
                        //FlexMatReqVsIssue.Refresh();
                    }
                }
                else
                {
                    GrdPurchaseBillEntry.Cols.Count = 27;
                    GrdPurchaseBillEntry.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dt = BL.SelectPurchaseBillSummary(TxtSVocherNo.Text, txtSLocationCode.Text, TxtSGRNNo.Text, TxtSBillNo.Text, TxtAccCode.Text, CmbSGRNType.Text, TxtSPartyCode.Text, TxtFrom.Text, TxtTo.Text, CmbSGRNType.Text + "Detailed",DtAllocate);
                    if (dt.Rows.Count > 0)
                    {
                        GrdPurchaseBillEntry.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdPurchaseBillEntry.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdPurchaseBillEntry.Tree.Column = 0;
                        ////set merging, dragging and freezing permissions
                        GrdPurchaseBillEntry.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdPurchaseBillEntry.AllowDragging = AllowDraggingEnum.Both;
                        GrdPurchaseBillEntry.AllowFreezing = AllowFreezingEnum.Both;


                        GrdPurchaseBillEntry[0, 0] = "SL No.";
                        GrdPurchaseBillEntry[0, 1] = "Voucher No";
                        GrdPurchaseBillEntry[0, 2] = "Voucher Date";
                        GrdPurchaseBillEntry[0, 3] = "Type";
                        GrdPurchaseBillEntry[0, 4] = "Party Code";
                        GrdPurchaseBillEntry[0, 5] = "Party Name";
                        GrdPurchaseBillEntry[0, 6] = "Bill No";
                        GrdPurchaseBillEntry[0, 7] = "Bill Date";
                        GrdPurchaseBillEntry[0, 8] = "Bill Amount";
                        GrdPurchaseBillEntry[0, 9] = "Bill Difference";
                        GrdPurchaseBillEntry[0, 10] = "Base Amount";
                        GrdPurchaseBillEntry[0, 11] = "Tax type";
                        GrdPurchaseBillEntry[0, 12] = "Tax Per";
                        GrdPurchaseBillEntry[0, 13] = "Tax Amount";
                        GrdPurchaseBillEntry[0, 14] = "Net Total";
                        GrdPurchaseBillEntry[0, 15] = "Round Amount";
                        GrdPurchaseBillEntry[0, 16] = "Material Code";
                        GrdPurchaseBillEntry[0, 17] = "Material Name";
                        GrdPurchaseBillEntry[0, 18] = "Received Qty";
                        GrdPurchaseBillEntry[0, 19] = "Material Rate";
                        GrdPurchaseBillEntry[0, 20] = "Material Amount";
                        GrdPurchaseBillEntry[0, 21] = "Account Code";
                        GrdPurchaseBillEntry[0, 22] = "Account Name";
                        GrdPurchaseBillEntry[0, 23] = "Account Amount";
                        GrdPurchaseBillEntry[0, 24] = "Costcenter Code";
                        GrdPurchaseBillEntry[0, 25] = "Costcenter Name";
                        GrdPurchaseBillEntry[0, 26] = "Amount";
                        //*** Level One ***//
                        int j = 0;
                      //  Double Subtotal = 0.00, BillAmount = 0.00, TaxAmount = 0.00, Nettotal = 0.00, Roundtotal = 0.00, AccountAmount = 0.00, BillDiff = 0.00;
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            GrdPurchaseBillEntry.Rows.Add();
                            GrdPurchaseBillEntry[i, 1] = dt.Rows[j]["VoucherNo"].ToString();
                            GrdPurchaseBillEntry[i, 2] = Convert.ToDateTime(dt.Rows[j]["VoucherDate"]).ToString("dd/MM/yyyy");
                            GrdPurchaseBillEntry[i, 3] = dt.Rows[j]["GrnType"].ToString();
                            GrdPurchaseBillEntry[i, 4] = dt.Rows[j]["PartyCode"].ToString();
                            GrdPurchaseBillEntry[i, 5] = dt.Rows[j]["PartyName"].ToString();
                            GrdPurchaseBillEntry[i, 6] = dt.Rows[j]["BillNo"].ToString();
                            GrdPurchaseBillEntry[i, 7] = Convert.ToDateTime(dt.Rows[j]["BillDate"]).ToString("dd/MM/yyyy");
                            GrdPurchaseBillEntry[i, 8] = dt.Rows[j]["BillAmount"].ToString();
                            GrdPurchaseBillEntry[i, 9] = dt.Rows[j]["BillDifferentAmount"].ToString();
                            GrdPurchaseBillEntry[i, 10] = dt.Rows[j]["SubTotal"].ToString();
                            GrdPurchaseBillEntry[i, 11] = dt.Rows[j]["TaxType"].ToString();
                            GrdPurchaseBillEntry[i, 12] = dt.Rows[j]["TaxPer"].ToString();
                            GrdPurchaseBillEntry[i, 13] = dt.Rows[j]["TaxAmount"].ToString();
                            GrdPurchaseBillEntry[i, 14] = dt.Rows[j]["NetTotal"].ToString();
                            GrdPurchaseBillEntry[i, 15] = dt.Rows[j]["RoundAmount"].ToString();

                            GrdPurchaseBillEntry[i, 16] = dt.Rows[j]["MaterialCode"].ToString();
                            GrdPurchaseBillEntry[i, 17] = dt.Rows[j]["MaterialName"].ToString();
                            GrdPurchaseBillEntry[i, 18] = dt.Rows[j]["ReceivedQty"].ToString();
                            GrdPurchaseBillEntry[i, 19] = dt.Rows[j]["Rate"].ToString();
                            GrdPurchaseBillEntry[i, 20] = dt.Rows[j]["Amount"].ToString();
                            GrdPurchaseBillEntry[i, 21] = dt.Rows[j]["AccountCode"].ToString();
                            GrdPurchaseBillEntry[i, 22] = dt.Rows[j]["AccountName"].ToString();
                            GrdPurchaseBillEntry[i, 23] = dt.Rows[j]["Debit"].ToString();

                            GrdPurchaseBillEntry[i, 24] = dt.Rows[j]["CostCenterCode"].ToString();
                            GrdPurchaseBillEntry[i, 25] = dt.Rows[j]["CostCenterName"].ToString();
                            GrdPurchaseBillEntry[i, 26] = dt.Rows[j]["CCAmount"].ToString();

                            //Subtotal = Subtotal + Convert.ToDouble(dt.Rows[j]["SubTotal"].ToString());
                            //BillAmount = BillAmount + Convert.ToDouble(dt.Rows[j]["BillAmount"].ToString());
                            //TaxAmount = TaxAmount + Convert.ToDouble(dt.Rows[j]["TaxAmount"].ToString());
                            //Nettotal = Nettotal + Convert.ToDouble(dt.Rows[j]["NetTotal"].ToString());
                            //Roundtotal = Roundtotal + Convert.ToDouble(dt.Rows[j]["RoundAmount"].ToString());
                            //AccountAmount = AccountAmount + Convert.ToDouble(dt.Rows[j]["Debit"].ToString());
                            //BillDiff = BillDiff + Convert.ToDouble(dt.Rows[j]["BillDifferentAmount"].ToString());
                            //GrdPurchaseBillEntry[i, 3] = dt.Rows[j]["RetQuantity"].ToString();
                            j++;
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseBillEntry);
                        //GrdPurchaseBillEntry.Rows.Add();
                       // int m = 0;
                        //m = GrdPurchaseBillEntry.Rows.Count;
                        //GrdPurchaseBillEntry[m - 1, 5] = "SUB TOTAL";
                        //GrdPurchaseBillEntry[m - 1, 8] = BillAmount.ToString();
                        //GrdPurchaseBillEntry[m - 1, 9] = BillDiff.ToString();
                        //GrdPurchaseBillEntry[m - 1, 10] = Subtotal.ToString();
                        //GrdPurchaseBillEntry[m - 1, 13] = TaxAmount.ToString();
                        //GrdPurchaseBillEntry[m - 1, 14] = Nettotal.ToString();
                        //GrdPurchaseBillEntry[m - 1, 15] = Roundtotal.ToString();
                        //GrdPurchaseBillEntry[m - 1, 18] = AccountAmount.ToString();
                        ////GrdGrnSumm.Rows[0].AllowMerging = true;
                        //GrdPurchaseBillEntry.Rows[m - 1].StyleNew.BackColor = Color.LightCoral;
                        //GrdPurchaseBillEntry.Rows[m - 1].StyleNew.Font = new Font("ARIAL", 12, FontStyle.Bold);
                        GrdPurchaseBillEntry.AutoSizeCols();
                    }
                }
                //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, -1, 7, "RwQty");
                //GrdPurchaseBillEntry.Subtotal(AggregateEnum.Sum, 0, 1, 7, "RecQuantity");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtSLocationCode.Clear();
            txtSLocationName.Clear();
            TxtSPartyCode.Clear();
            TxtSPartyName.Clear();
            TxtAccCode.Clear();
            TxtAccName.Clear();
            TxtSGRNNo.Clear();
            TxtSVocherNo.Clear();
            TxtSBillNo.Clear();
            GrdPurchaseBillEntry.Rows.Count = 1;
            CmbSGRNType.Text = "With GRN";
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPurchaseBillEntry.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(DTP4.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdPurchaseBillEntry.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdPurchaseBillEntry.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtCostCenterCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtCostCenterCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtCostCenterCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void chkALLCate_CheckedChanged(object sender, EventArgs e)
        {
            if (chkALLCate.Checked == true)
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, true);
            }
            else
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, false);
            }
        }

        
    }
}
