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
    public partial class SalesRegister : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public SalesRegister()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        
        private void InvoiceReport_Load(object sender, EventArgs e)
        {
           SW.SWRowHeaderNoComp(GrdInv);
           //GrdInv.RowCount = 2;

           TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
           }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                string SQLQuery = "",Condition = "",Condition1 = "",Condition2 = "";

                switch (_strOpt)
                {
                    case "Location":
                        SQLQuery = "select distinct  a.LocationCode,b.LocationName from Tbl_InvoiceHd1 a,Tbl_Location b where a.LocationCode = b.LocationCode and accyear ='" + MdlAuto.StrAccYear + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)";

                        if ((!string.IsNullOrEmpty(txtStateCode.Text)) && (!string.IsNullOrEmpty(txtCostCenterCode.Text)))
                        {
                            Condition = " and b.StateCode = '" + txtStateCode.Text + "' and b.CostCategory = '" + txtCostCenterCode.Text + "'";
                            SQLQuery = SQLQuery + Condition;
                        }
                        else if (!string.IsNullOrEmpty(txtStateCode.Text))
                        {
                            Condition1 = " and b.StateCode = '"+txtStateCode.Text+"'";
                            SQLQuery = SQLQuery + Condition1;
                        }
                        else if(!string.IsNullOrEmpty(txtCostCenterCode.Text))
                        {
                            Condition2 = " and b.CostCategory = '"+txtCostCenterCode.Text+"'";
                            SQLQuery = SQLQuery + Condition2;
                        }
                        SW.SWComSearch(SQLQuery, "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CostCenter":
                        SQLQuery = "SELECT distinct A.CostCategory,B.CostCategoryName FROM Tbl_Location A,Tbl_CostCategory B where A.CostCategory = B.CostCategoryCode";

                        if ((!string.IsNullOrEmpty(txtStateCode.Text)) && (!string.IsNullOrEmpty(TxtLocationCode.Text)))
                        {
                            Condition = " and A.StateCode = '" + txtStateCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'";
                            SQLQuery = SQLQuery + Condition;
                        }
                        else if (!string.IsNullOrEmpty(txtStateCode.Text))
                        {
                            Condition1 = " and A.StateCode = '"+txtStateCode.Text+"'";
                            SQLQuery = SQLQuery + Condition1;
                        }
                        else if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                        {
                            Condition2 = " and A.LocationCode = '" + TxtLocationCode.Text + "'";
                            SQLQuery = SQLQuery + Condition2;
                        }

                        SW.SWComSearch(SQLQuery, "CostCenter", "A.CostCategory", "B.CostCategoryName", this, "where", "CostCategory Code", "CostCategory Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        break;


                    case "State":
                        SQLQuery = "SELECT distinct A.StateCode,B.StateName FROM Tbl_Location A,Tbl_State B where A.StateCode = B.StateCode";

                        if ((!string.IsNullOrEmpty(txtCostCenterCode.Text)) && (!string.IsNullOrEmpty(TxtLocationCode.Text)))
                        {
                            Condition = " and A.CostCategory = '" + txtCostCenterCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'";
                            SQLQuery = SQLQuery + Condition;
                        }
                        else if (!string.IsNullOrEmpty(txtCostCenterCode.Text))
                        {
                            Condition1 = " and A.CostCategory = '" + txtCostCenterCode.Text + "'";
                            SQLQuery = SQLQuery + Condition1;
                        }
                        else if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                        {
                            Condition2 = " and A.LocationCode = '" + TxtLocationCode.Text + "'";
                            SQLQuery = SQLQuery + Condition2;
                        }

                        SW.SWComSearch(SQLQuery, "State", "A.StateCode", "B.StateName", this, "where", "State Code", "State Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                                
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

                    case "State":
                        txtStateCode.Text = FrmView.listvar;
                        txtStateName.Text = FrmView.ListSubVar;
                        break;

                    case "CostCenter":
                        txtCostCenterCode.Text = FrmView.listvar;
                        txtCostCenterName.Text = FrmView.ListSubVar;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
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

        private void txtStateCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("State");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtStateCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("State");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtStateCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("State");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
                    FrmV.Show(this);
                    e.Handled = true;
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
            GrdInv.Cols = 14;
            GrdInv.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }
        public void LoadReport()
        {
            try
            {
                GrdInv.Cols = 24;
                GrdInv.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
              
                 dt = Bl.SalesRegisterNew(TxtLocationCode.Text,txtCostCenterCode.Text,txtStateCode.Text, MdlAuto.StrAccYear,Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"),Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtInvoiceNo.Text, "FirstLevel");
                //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, txtStateCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, txtCostCenterCode.Text, "SecondLevel");
                if (dt.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "SL No";
                    GrdInv[0, 1] = "Location Code";
                    GrdInv[0, 2] = "Location Name";
                    GrdInv[0, 3] = "Invoice Type";
                    GrdInv[0, 4] = "Invoice No";
                    GrdInv[0, 5] = "Invoice Date";
                    GrdInv[0, 6] = "Customer Code";
                    GrdInv[0, 7] = "Customer Name";
                    GrdInv[0, 8] = "TinNo";
                    GrdInv[0, 9] = "CstNo";
                    GrdInv[0, 10] = "EccNo";
                    GrdInv[0, 11] = "Total Qty";
                    GrdInv[0, 12] = "Packing Amount";
                    GrdInv[0, 13] = "Assessable Value";
                    GrdInv[0, 14] = "CGST Percentage";
                    GrdInv[0, 15] = "CGST Amount";
                    GrdInv[0, 16] = "SGST Percentage";
                    GrdInv[0, 17] = "SGST Amount";
                    GrdInv[0, 18] = "IGST Percentage";
                    GrdInv[0, 19] = "IGST Amount";
                    GrdInv[0, 20] = "Net Sale Value";
                    GrdInv[0, 21] = "Net Amount";
                    GrdInv[0, 22] = "Round Off";
                    GrdInv[0, 23] = "Total Amount";
             


                    //GrdInv.OutlineCol = 0;
                    //GrdInv.set_ColWidth(0, 250);
                    //*** Level One ***//
                    //int j = 0;
                    Double TotalQuantity = 0, TotalProduct = 0, TotalSchAmt = 0, TotalSpclDis = 0, TotalCashDis = 0, TotalAssValue = 0, TotalNetSaleValue = 0,
                        TotalEDAmount = 0, TotalCessAmount = 0, TotalShCessAmount = 0, TotalVATAmount = 0, TotalCSTAmount = 0, TotalAmount = 0,TotalRound = 0,
                        TotalNetAmount = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        //GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        //GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = (i + 1).ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = dt.Rows[i]["LocationName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dt.Rows[i]["InvoiceType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dt.Rows[i]["InvoiceNo"].ToString();
                        if (!string.IsNullOrEmpty(dt.Rows[i]["InvoiceDate"].ToString()))
                        {
                            GrdInv[GrdInv.Rows - 1, 5] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows - 1, 5] = "";
                        }
                        GrdInv[GrdInv.Rows - 1, 6] = dt.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dt.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dt.Rows[i]["TinNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dt.Rows[i]["CstNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dt.Rows[i]["EccNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dt.Rows[i]["ToalQuantity"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dt.Rows[i]["PackingAmt"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dt.Rows[i]["AssValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dt.Rows[i]["CGSTPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dt.Rows[i]["CGSTAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dt.Rows[i]["SGSTPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dt.Rows[i]["SGSTAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dt.Rows[i]["IGSTPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = dt.Rows[i]["IGSTAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 20] = dt.Rows[i]["NetSaleValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 23] = dt.Rows[i]["TotalAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 22] = dt.Rows[i]["RoundAmount"].ToString();
                        TotalQuantity = TotalQuantity + Convert.ToDouble(dt.Rows[i]["ToalQuantity"]);
                        TotalProduct = TotalProduct + Convert.ToDouble(dt.Rows[i]["PackingAmt"]);
                        TotalAssValue = TotalAssValue + Convert.ToDouble(dt.Rows[i]["AssValue"]);
                        TotalNetSaleValue = TotalNetSaleValue + Convert.ToDouble(dt.Rows[i]["NetSaleValue"]);
                        TotalEDAmount = TotalEDAmount + Convert.ToDouble(dt.Rows[i]["CGSTAmount"]);
                        TotalCessAmount = TotalCessAmount + Convert.ToDouble(dt.Rows[i]["SGSTAmount"]);
                        TotalShCessAmount = TotalShCessAmount + Convert.ToDouble(dt.Rows[i]["IGSTAmount"]);
                        TotalAmount = TotalAmount + Convert.ToDouble(dt.Rows[i]["TotalAmount"]);
                        TotalNetAmount = TotalNetAmount + Convert.ToDouble(dt.Rows[i]["RoundAmount"]);


                    }
                    DataTable DtTotal = Bl.SalesRegisterNew(TxtLocationCode.Text, txtCostCenterCode.Text, txtStateCode.Text, MdlAuto.StrAccYear, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"), TxtInvoiceNo.Text, "Total");

                    if (DtTotal.Rows.Count > 0)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 11] = Math.Round(TotalQuantity, 2); //DtTotal.Rows[0]["ToalQuantity"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = Math.Round(TotalProduct, 2); //DtTotal.Rows[0]["ProductTotal"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = Math.Round(TotalAssValue, 2);//DtTotal.Rows[0]["AssValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = Math.Round(TotalEDAmount,2);//DtTotal.Rows[0]["EDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = Math.Round(TotalCessAmount,2);//DtTotal.Rows[0]["CessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = Math.Round(TotalShCessAmount, 2);//DtTotal.Rows[0]["ShCessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 20] = Math.Round(TotalNetSaleValue, 2);
                        GrdInv[GrdInv.Rows - 1, 23] = Math.Round(TotalAmount,2);//DtTotal.Rows[0]["Others"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 29] = Math.Round(TotalRound, 2);//DtTotal.Rows[0]["TotalAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 22] = Math.Round(TotalNetAmount, 2);

                        GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, true);
                        GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.DarkBlue);


                      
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
                    MessageBox.Show("Location Code Should Not Be Empty");
                    return;
                }
                LoadReport();
                
                //int j = 0;
                //_flex.SetDataBinding(null, string.Empty);
                //ds.Clear();
                //_flex.Rows.Count = 1;
                //DataTable dt1 = new DataTable();
                //dt1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, txtStateCode.Text, CmbInvType.Text , TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, txtCostCenterCode.Text);
                //if (dt1.Rows.Count > 0)
                //    {
                //     // GrdInv.DataSource = dt1;

                //        for (int k = 4; k < GrdInv.Cols.Count; k++)
                //        {
                //            GrdInv.Subtotal(AggregateEnum.Sum,2,-1,k,"Grand Total");
                //        }
                //        GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //    }


                GrdInv.AutoSizeCol(1, 50);
                GrdInv.AutoSizeCol(3, 15);
                SW.SWRowHeaderNoComp(_flex);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
      
        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with The current Accounting year",SW.strCompanyName);
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(dateTimePicker2.Text)> SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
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

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if(TxtLocationCode.Text !="")
                    {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void txtCostCenterCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                    Callsearch("CostCenter");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
                    FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCostCenterCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
                        FrmV.Show(this);
                        e.Handled = true;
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

        private void txtCostCenterCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCenter");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InvoiceReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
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

        private void InvoiceReport_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbInvType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbInvType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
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

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtCostCenterName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRegisterRpt");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCostCenterCode_Enter(object sender, EventArgs e)
        {

        }

        private void txtCostCenterCode_Leave(object sender, EventArgs e)
        {

        }

        private void txtStateCode_Enter(object sender, EventArgs e)
        {

        }

        private void txtStateCode_Leave(object sender, EventArgs e)
        {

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
                        if (TxtFrom.Text != "")
                        {

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                            }
                        }
                    }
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
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
