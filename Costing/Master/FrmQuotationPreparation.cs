using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;


namespace SWOT_MFG
{
    public partial class FrmQuotationPreparation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable Dt1 = new DataTable();
        public FrmQuotationPreparation()
        {
            InitializeComponent();
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Quot":
                    SW.SWComSearch("select distinct ProductNo,ProductName from Tbl_ProductDetailsHd", "Quot", "ProductNo", "ProductName", this, "", "ProductNo", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Quot":
                    txtPartno.Text = FrmView.listvar;
                    txtPartname.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void txtPartno_DoubleClick_1(object sender, EventArgs e)
        {

            try
            {
                Callsearch("Quot");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmQuotationPreparation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPartno_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(txtPartno, label4, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPartno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Quot");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmQuotationPreparation");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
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

        private void txtPartno_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Quot");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmQuotationPreparation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void txtPartno_Leave_1(object sender, EventArgs e)
        {
            try
            {
                //label8.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            String HtmlStream1;
            HtmlStream1 = "<html><body><style type='text/css'>.lblcaptions{	font: bold small Verdana;}.mainTable{	background: #F7F6F3; color: #333333;}</style><table class='mainTable' cellpadding='0' cellspacing='0' border='1' width='100%'>";
            HtmlStream1 += "<tr><td style='text-align:left; color:Black'colspan='26'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:left; color:Black'colspan='26'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='3'><b>918</b></td>";
            HtmlStream1 += "<td style='text-align:center; '></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='2'></td>";
            HtmlStream1 += "<td style='text-align:left; ' colspan='6'>PART NAME:</td>";
            HtmlStream1 += "<td style='text-align:left;' colspan='7'>" + txtPartname.Text + "</td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='3'></td>";
            HtmlStream1 += "<td style='text-align:center; ' ></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='2'>Prepared Date</td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='2'>26.06.2015</td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='3' ></td>";
            HtmlStream1 += "<td style='text-align:center; ' ></td>";
            HtmlStream1 += "<td style='text-align:left; ' colspan='6'>PART NO:</td>";
            HtmlStream1 += "<td style='text-align:left;' colspan='7'>" + txtPartno.Text + "</td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='3'></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='2'>Prepared By</td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='2'>R.Balaji</td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='25' ></td>";
            HtmlStream1 += "<td style='text-align:center; ' ></td></tr>";


            HtmlStream1 += "<tr><td style='text-align:center; ' rowspan='2' >SYM</td>";
            HtmlStream1 += "<td style='text-align:center; ' ></td>";
            HtmlStream1 += "<td style='text-align:left;' rowspan='2'>PART NO</td>";
            HtmlStream1 += "<td style='text-align:left;' rowspan='2'>PART NAME</td>";
            HtmlStream1 += "<td style='text-align:left;' rowspan='2'>MATL</td>";
            HtmlStream1 += "<td style='text-align:left;' rowspan='2'>Grade</td>";
            HtmlStream1 += "<td style='text-align:left;' colspan='4'>Sheet data</td>";
            HtmlStream1 += "<td style='text-align:left;' colspan='6'>Blank data</td>";
            HtmlStream1 += "<td style='text-align:center;' rowspan='2'>Yeild/Sheet</td>";
            HtmlStream1 += "<td style='text-align:center;' rowspan='2'>Input RM Wt.(kg.)</td>";
            HtmlStream1 += "<td style='text-align:center;' rowspan='2'>**RM Rate(Rs.)</td>";
            HtmlStream1 += "<td style='text-align:center;' rowspan='2'>Gross input cost(Rs.)(Rs.)</td>";
            HtmlStream1 += "<td style='text-align:center;' rowspan='2'>Fin.Comp.Wt.(kg)</td>";
            HtmlStream1 += "<td style='text-align:center;' colspan='3'>SCRAP Recovery</td>";
            HtmlStream1 += "<td style='text-align:center;' rowspan='2'>Net Matl.Cost for the product(Rs.)</td>";
            HtmlStream1 += "<td style='text-align:center;' rowspan='2'>Remarks-</td></tr>";

            HtmlStream1 += "<tr><td style='text-align:center; 'colspan='1' ><b></b></td>";
            HtmlStream1 += "<td style='text-align:center;' >L</td>";
            HtmlStream1 += "<td style='text-align:center;' >W</td>";
            HtmlStream1 += "<td style='text-align:center;' >T</td>";
            HtmlStream1 += "<td style='text-align:center;' >Wt.(kgs.)</td>";
            HtmlStream1 += "<td style='text-align:center;' >L</td>";
            HtmlStream1 += "<td style='text-align:center;' >W</td>";
            HtmlStream1 += "<td style='text-align:center;' >Yield(Nos.)</td>";
            HtmlStream1 += "<td style='text-align:center;' >Wt.(kg.)</td>";
            HtmlStream1 += "<td style='text-align:center;' >Units/Product</td>";
            HtmlStream1 += "<td style='text-align:center;' >Total Blank Wt.</td>";
            HtmlStream1 += "<td style='text-align:center;' >Wt(kg)</td>";
            HtmlStream1 += "<td style='text-align:center;' >Rate(Rs.)</td>";
            HtmlStream1 += "<td style='text-align:center;' >Cost(Rs.)</td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; 'colspan='20'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center;' colspan='4'>SUB TOTAL(A)</td>";
            HtmlStream1 += "<td style='text-align:center;' colspan='1'></td>";
            HtmlStream1 += "<td style='text-align:center;' colspan='1'</td></tr>";

            //Bill of Material
            DataTable dtbom = new DataTable();
            dtbom = BL.QuotationPreparation(txtPartno.Text, "BOM");
            foreach (DataRow drbom in dtbom.Rows)
            {
                HtmlStream1 += "<tr><td></td><td></td><td style='text-align:left;' >" + drbom["PartNo"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:left;' >" + drbom["PartName"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:left;' >" + drbom["Standard"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:left;' >" + drbom["Grade"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:left;' >" + drbom["SLength"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:left;' >" + drbom["SWidth"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["SThickness"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["SWeight"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["BLength"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["BYield"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["BWeight"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["BUnitProd"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["TotalBlank"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["YieldSheet"].ToString() + "</td>";

                HtmlStream1 += "<td style='text-align:center;' >" + drbom["RMWeight"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["RMRate"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["Grossinput"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["FinalCompWght"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["SWeight"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["SRate"].ToString() + "</td>";

                HtmlStream1 += "<td style='text-align:center;' >" + drbom["SCost"].ToString() + "</td>";
                HtmlStream1 += "<td style='text-align:center;' >" + drbom["NetCostProduct"].ToString() + "</td>";
                //HtmlStream1 += "<td style='text-align:center;' >" + drbom["Remarks"].ToString() + "</td></tr>";
            }

            HtmlStream1 += "<tr><td style='text-align:center; 'colspan='25'><b>CONVERSION COST</b></td>";
            HtmlStream1 += "<td style='text-align:center; colspan='1' </td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; 'colspan='25'><b>IN-HOUSE</b></td>";
            HtmlStream1 += "<td style='text-align:center; colspan='1' </td></tr>";
            HtmlStream1 += "<tr><td style='text-align:left; rowspan='2'><b></b></td>";
            HtmlStream1 += "<td style='text-align:left; rowspan='2'><b></b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>SYM</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>PART NO</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2' colspan='5'><b>PART NAME</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>Batch qty</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>OP-No.</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2' colspan='6'><b>operation</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2' colspan='2'><b>Machine</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>Capacity</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' colspan='2'><b>Process usage</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>Rate(Rs)</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>Units/Product</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' rowspan='2'><b>Cost(Rs)</b></td>";
            HtmlStream1 += "<td style='text-align:left; ' colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td></td><td></td><td style='text-align:center; ' colspan='1'><b>Qty</b></td>";
            HtmlStream1 += "<td style='text-align:center;  ' colspan='1'><b>UOM</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";


            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='21'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='3'>SUB TOTAL(B)</td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' rowspan='16' colspan='11'<b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='14'><b>BOC</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='1'<b>SYM</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='5'><b>PART No.</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='4'><b>PARTN NAME</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>qty</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>UOM</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>Rate</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>Cost(Rs)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";

            HtmlStream1 += "<tr><td style='text-align:center; ' rowspan='4' colspan='6'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='7'><b>Total Boc Cost(C )</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='7'><b>Tool Maintenance cost (@2%  On (B)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='7'><b>Over heads (20% of process cost)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='7'><b>SUB TOTAL(D)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";


            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='13'><b>CONSUMABLES</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='1'><b>Sl No.</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='5'><b>PART No.</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='4'><b>PART NAME</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>qty</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>UOM</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>Rate (Rs)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b>Cost (Rs)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";

            HtmlStream1 += "<tr><td style='text-align:center; ' rowspan='8' colspan='15'><b></b></td></tr>";
            HtmlStream1 += "<tr></tr><tr></tr><tr></tr><tr></tr><tr></tr><tr></tr><tr></tr><tr</tr><tr><td style='text-align:center; ' rowspan='3' colspan='17'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; '  colspan='7'><b>SUB TOTAL(E)</b></td>";
            HtmlStream1 += "<td style='text-align:center; '  colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; '  colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; '  colspan='7'><b>INDIRECT COST</b></td>";
            HtmlStream1 += "<td style='text-align:center; '  colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; '  colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; '  colspan='7'><b>Rejection (@1% of Sub total Matl+ process cost+BOC)</b></td>";
            HtmlStream1 += "<td style='text-align:center; '  colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; '  colspan='1'><b></b></td></tr>";

            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='10'><b>Packing cost details</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='16'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' rowspan='3' colspan='1'><b>Sl No.</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' ><b>Item no.</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' ><b>Item</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' ><b>Qty</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' ><b>UOM</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' ><b>Rate(Rs)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' colspan='2'><b>Units/item</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' ><b>Cost</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' rowspan='3' colspan='7'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='7'><b>SUB TOTAL(F)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='1'><b></b></td></tr>";
            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='1'><b></b></td></tr>";

            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='1'><b>1</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='7'><b>BASIC PRICE (A+D+E+F)</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td></tr>";

            HtmlStream1 += "<tr><td style='text-align:center; ' colspan='1'><b>2</b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='1'><b></b></td>";
            HtmlStream1 += "<td style='text-align:center; ' colspan='9'><b></b></td></tr>";

            HtmlStream1 += "    </table></body></html>";


            //HtmlStream1 += "<tr><td style='text-align:left; background-color:GreenYellow'><b>SYM</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>PART NO</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>PART NAME</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>MATL</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Grade</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow' colspan='3'><b>Sheet data</b></td>";
            //HtmlStream1 += "<tr><td style='text-align:left; background-color:GreenYellow'><b>L</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>W</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>T</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Wt.(kgs.)</b></td></tr>";

            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow' colspan='3'><b>Blank data</b></td>";
            //HtmlStream1 += "<tr><td style='text-align:left; background-color:GreenYellow'><b>L</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>W</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Yield(Nos.)</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Wt.(kg.)</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Units/Product</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Total Blank Wt.</b></td></tr>";

            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Yeild Sheet</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Input RM Wt.(kg.)</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>RM Rate(Rs.)</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Gross input cost(Rs.)</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Fin.Com p.Wt.(kg)</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>SCRAP Recovery</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Net Matl.Cost for the product(Rs.)</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>Remarks-</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>CostI</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>recycledtimeI</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>costrecycledI</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>packchargeI</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>costprodI</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>ePackMat</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>ecostpackmat</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>enoofproduct</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>ecost</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>erecycledno</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>epackcharge</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>ecostprod</b></td>";
            //HtmlStream1 += "<td style='text-align:left; background-color:GreenYellow'><b>totcost</b></td></tr>

            //System.IO.StreamWriter file = new System.IO.StreamWriter(Server.MapPath("~\\Reports\\QuotationPreparation -" + Session["UserId"] + ".xls"));
            //file.WriteLine(HtmlStream1);
            //file.Close();
            //Response.Redirect("~\\Reports\\QuotationPreparation -" + Session["UserId"] + ".xls");
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.InitialDirectory = @"C:\";
            sfd.Filter = "Excel files (*.xls)|*.xls";
            sfd.FilterIndex = 0;
            sfd.RestoreDirectory = true;
            sfd.Title = "Export Excel File To";
            if (sfd.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                string path = sfd.FileName;
                System.IO.StreamWriter file = new System.IO.StreamWriter(path);
                file.WriteLine(HtmlStream1);

                file.Close();
                System.Diagnostics.Process.Start(sfd.FileName);

              //  MessageBox.Show("Exported Successfully");
            }


        }


    }
}
