using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;
using System.IO;
using ZXing;

namespace SWOT_MFG
{
    public partial class FrmSubDc : Form
    {
        //SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        ReportDocument RptOut = new ReportDocument();
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "", SupInspNo = "";
        int _intIncNo;
        String TOP = "";
        // Boolean CheckFlag = true;
        DataTable DtData1, DtData2, DtData3, DtData7, DtPOcheck;//, DtData;
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataTable Dtcheck = new DataTable();
        DataRow DRow1;
        DataRow DtcheckDRow1, DtPOcheckDRow1;
        bool Flag = true;
        DataRow DRow2;
        Double OldQty = 0;
        double Amtwords = 0.00;
        String PopUp = "";
        String LState = "", VState = "";
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataRow DRow5 = null;
        DataRow DRow6 = null;
        DataRow DRow7 = null;
        Double s;
        //  int IncNo;
        String Scdc = "Subcontractor DC";
        public FrmSubDc(String DCNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(DCNo))
            {

                TbSubDc.TabPages.Remove(Edit);
                StrAction = "Update";
                BtnSubmit.Text = "&Update";

                string sp = Convert.ToString(DCNo);
                string[] no = sp.Split('/');
                TxtDesMemoNo.Text = no[0].Substring(no[0].Length - 8, 8);
                //TxtDesMemoNo.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                //TxtAccYear.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                ChkRework.Enabled = false;
                DisplayHeaderTable1(DCNo);
                DisplayDtTable(DCNo);
                DisplayIssueTable(DCNo, "SelectIssue");
                DisplayOperationTable(DCNo, "SelectOp");
                DisplayInnerTable1(DCNo);
                TbSubDc.SelectedTab = Add;
                PopUp = "11";
            }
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

        private void FrmSubDc_Load(object sender, EventArgs e)
        {
            try
            {
                if (PopUp == "")
                {
                    SW.SWGridColor(GrdDespatch);
                    SW.SWGridColor(GrdIssue);
                    SW.SWGridColor(GrdOperation);
                    SW.SWGridColor(GrdFillGrid);
                    SW.SWRowHeaderNo(GrdFillGrid);
                    TxtLocationCode.Focus();
                    GrdDespatch.Enabled = true;

                    if (MdlAuto.UNAPPROVEDVENDOR == "1")
                    {
                        GrdFillGrid.Columns[3].Visible = false;
                        label2.Visible = false;
                        TxtSSCName.Visible = false;
                        TxtSSCCode.Visible = false;




                    }
                    else
                    {
                        GrdFillGrid.Columns[3].Visible = true;
                        label2.Visible = true;
                        TxtSSCName.Visible = true;
                        TxtSSCCode.Visible = true;
                    }
                    //string aa = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedVendor"]).ToString();
                    //string bb = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedtrue"]).ToString();
                    //string cc = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedfalse"]).ToString();
                    //if (aa == bb)
                    //{

                    // GrdFillGrid.Columns[3].Visible =false;
                    // label2.Visible = false;
                    // TxtSSCName.Visible = false;
                    // TxtSSCCode.Visible = false;

                    //}
                    //else if (aa == cc)
                    //{
                    //    GrdFillGrid.Columns[3].Visible = true;
                    //    label2.Visible = true;
                    //    TxtSSCName.Visible = true;
                    //    TxtSSCCode.Visible = true;

                    //}
                    //DTP1.Value = DateTime.Now;
                    //DTP2.Value = DateTime.Now;
                    //DTP3.Value = DateTime.Now;
                    DataSet DS = new DataSet();
                    DS = BL.Storessettingscreen("SelectTray", "");
                    int row = DS.Tables[0].Rows.Count;
                    //if (row > 0)
                    //{
                    //    if (Convert.ToString(DS.Tables[0].Rows[0]["ScdcTrayApplicable"]) == "Yes")
                    //    {
                    //        //GrdDespatch.Columns[38].Visible = true;

                    //    }
                    //    else
                    //    {
                    //        GrdDespatch.Columns[38].Visible = false;

                    //    }
                    //}
                    //else
                    //{
                    //    GrdDespatch.Columns[38].Visible = false;
                    //}

                    SW.SWRowHeaderNo(GrdDespatch);
                    SW.SWRowHeaderNo(GrdIssue);
                    SW.SWRowHeaderNo(GrdIssueItem);
                    SW.SWRowHeaderNo(GrdIssueItem);
                    SW.SWGridColor(GrdFillGrid);
                    SW.SWFormButtonStatus(this, "");
                    SW.SetFunctionalrights("Stores", "Subcontractor DC");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DtData1 = new DataTable();
                    DtData1.Columns.Add("DesMemoNo", typeof(String));
                    DtData1.Columns.Add("JobCardNo", typeof(String));
                    DtData1.Columns.Add("ItemCode", typeof(String));
                    DtData1.Columns.Add("GroupCode", typeof(String));
                    DtData1.Columns.Add("IssueItemCode", typeof(String));
                    DtData1.Columns.Add("IssueItemName", typeof(String));
                    DtData1.Columns.Add("Norms", typeof(String));
                    DtData1.Columns.Add("IssueType", typeof(String));
                    DtData1.Columns.Add("JobPndQuantity", typeof(String));
                    DtData1.Columns.Add("IssueQuantity", typeof(String));
                    DtData1.Columns.Add("Uom", typeof(String));
                    DtData1.Columns.Add("ExpectedQty", typeof(String));
                    DtData1.Columns.Add("SINo", typeof(int));
                    DtData1.Columns.Add("RowNo", typeof(int));
                    DtData1.Columns.Add("Scrap", typeof(String));
                    DtData1.Columns.Add("Rate", typeof(String));
                    DtData1.Columns.Add("Amount", typeof(String));
                    DtData1.Columns.Add("NCPB", typeof(String));
                    DtData1.Columns.Add("Weight", typeof(String));

                    DtData2 = new DataTable();
                    DtData2.Columns.Add("DesMemoNo", typeof(String));
                    DtData2.Columns.Add("JobCardNo", typeof(String));
                    DtData2.Columns.Add("ItemCode", typeof(String));
                    DtData2.Columns.Add("OperationCode", typeof(String));
                    DtData2.Columns.Add("OperationName", typeof(String));
                    DtData2.Columns.Add("ColorCode", typeof(String));
                    DtData2.Columns.Add("Rate", typeof(String));
                    DtData2.Columns.Add("SINO", typeof(int));
                    DtData2.Columns.Add("RowNo", typeof(int));
                    DtData2.Columns.Add("opno", typeof(String));

                    DtData5.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("MaterialName", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("UOM", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Length", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Width", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Thickness", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Weight", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("StockType", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("SLNO", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("RowNo", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("PONO", typeof(string)));

                    DtData6.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("Deviation", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("PType", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("MGrnNo", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("MGrnItemcode", typeof(string)));

                    DtData3 = new DataTable();
                    DtData3.Columns.Add("JobCardNo", typeof(String));
                    DtData3.Columns.Add("MGrnno", typeof(String));
                    DtData3.Columns.Add("Mitemcode", typeof(String));
                    DtData3.Columns.Add("FGItemCode", typeof(String));
                    DtData3.Columns.Add("QTY", typeof(String));
                    DtData3.Columns.Add("GrnNo", typeof(string));


                    DtData7 = new DataTable();
                    DtData7.Columns.Add("DesMemoNo", typeof(String));
                    DtData7.Columns.Add("JobCardNo", typeof(String));
                    DtData7.Columns.Add("ItemCode", typeof(String));
                    DtData7.Columns.Add("ReturnItemCode", typeof(String));
                    DtData7.Columns.Add("TrayCode", typeof(String));
                    DtData7.Columns.Add("TrayName", typeof(String));
                    DtData7.Columns.Add("Qty", typeof(String));
                    DtData7.Columns.Add("SINO", typeof(int));
                    DtData7.Columns.Add("RowNo", typeof(int));

                    Dtcheck.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    Dtcheck.Columns.Add(new DataColumn("PndQty", typeof(double)));
                    Dtcheck.Columns.Add(new DataColumn("Rowno", typeof(double)));

                    DtPOcheck = new DataTable();
                    DtPOcheck.Columns.Add(new DataColumn("PONO", typeof(string)));
                    DtPOcheck.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    DtPOcheck.Columns.Add(new DataColumn("DcQty", typeof(double)));


                    //CmbDcType.Text = "With JobCard";
                    CmpStockType.Text = "InHouse";
                    TxtDesMemoDate.Enabled = true;
                    TxtDesMemoDate.ReadOnly = false;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    CmbDcType.Text = "General";
                    CodeGen();
                    AutoComplete();
                    groupBox4.Visible = true;
                }
                DataTable dt = new DataTable();
                dt = BL.SelectSCDcTray("TrayCheck");
                if (dt.Rows.Count > 0)
                {
                    string Tray = Convert.ToString(dt.Rows[0]["ScdcTrayApplicable"]);

                    if (Tray == "Yes")
                    {
                        //ChkTray.Visible = true;
                        LinkTray.Visible = true;
                    }
                    else
                    {
                        // ChkTray.Visible = false;
                        LinkTray.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = false;
            BtnCancel.Enabled = false;

        }
        private void FillGrid()
        {
            //GrdFillGrid.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectSCDcDS(TxtSDesMemoNo.Text, "Fill", TxtSLocCode.Text, TxtSSCCode.Text, TxtSJobCard.Text, SWOT_MFG.MdlAuto.StrAccYearNew, TxtFrom.Text, TxtTo.Text, DtData2);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                GrdFillGrid.Refresh();
            }
            //int row = DS.Tables[0].Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdFillGrid.Rows.Add();
            //        GrdFillGrid.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DesMemoNo"].ToString();
            //        GrdFillGrid.Rows[i].Cells[1].Value = Convert.ToDateTime( DS.Tables[0].Rows[i]["DesMemoDate"]).ToString("dd/MM/yyyy");
            //        GrdFillGrid.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubContCode"].ToString();
            //        GrdFillGrid.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubContName"].ToString();
            //    }
            //}
        }
        private void FillGrid1()
        {

            DataSet DS = new DataSet();
            DS = BL.SelectSCDcDS(TxtSDesMemoNo.Text, "ShowFill", TxtSLocCode.Text, TxtSSCCode.Text, TxtSJobCard.Text, SWOT_MFG.MdlAuto.StrAccYearNew, TxtFrom.Text, TxtTo.Text, DtData2);
           
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                GrdFillGrid.Refresh();
            }

        }

        private void SubTotal()
        {
            Double _Qty, _Rate, _Amount, _Amount1, _Rate1;
            _Amount = 0; _Rate1 = 0; _Amount1 = 0;
            double GST, GST1, _Tax, _Net, _TotTax, CGST, SGST, IGST, UTGST, _PFPer, _PFAmt, Freightper, FreightAmount, FreightAmount1, _PFAmt1;
            _Amount = 0; GST = 0.00;
            GST1 = 0.00; _Tax = 0.00; _Net = 0.00; _TotTax = 0.00; CGST = 0.00; SGST = 0.00; IGST = 0.00; UTGST = 0.00;
            _PFPer = 0.00; _PFAmt = 0.00; _PFAmt1 = 0.00;
            Freightper = 0.00; FreightAmount = 0.00; FreightAmount1 = 0.00;

            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                //for (int j = 0; j < GrdOperation.RowCount - 1; j++)
                //{
                //    _Rate = Convert.ToDouble(GrdOperation.Rows[j].Cells[2].Value);
                //    _Rate1 = _Rate1 + Convert.ToDouble(_Rate);
                //}
                //_Qty = Convert.ToDouble(GrdDespatch.Rows[i].Cells[14].Value);


                //_Amount = Convert.ToDouble(_Qty * _Rate1);
                //_Amount1 = _Amount1 + Convert.ToDouble(_Amount);
                //TxtSubTotal.Text = _Amount1.ToString("0.00");


                _Amount = Convert.ToDouble(GrdDespatch.Rows[i].Cells[23].Value);



                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (TxtSubConCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubConCode.Text);
                }
                if (Convert.ToDouble(GrdDespatch.Rows[i].Cells[24].Value) > 0.00)
                {
                    if (LState == VState)
                    {

                        GST = Convert.ToDouble(GrdDespatch.Rows[i].Cells[24].Value) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST1 = Convert.ToDouble(GrdDespatch.Rows[i].Cells[24].Value);
                        GST = 0.00;
                    }
                }
                else
                {
                    GST = 0.00;
                }
                GrdDespatch.Rows[i].Cells[25].Value = GST;
                GrdDespatch.Rows[i].Cells[27].Value = GST;
                GrdDespatch.Rows[i].Cells[29].Value = GST1;
                GrdDespatch.Rows[i].Cells[31].Value = 0.00;
                GrdDespatch.Rows[i].Cells[26].Value = (((_Amount) * GST) / 100).ToString("0.00");
                GrdDespatch.Rows[i].Cells[28].Value = (((_Amount) * GST) / 100).ToString("0.00");
                GrdDespatch.Rows[i].Cells[30].Value = (((_Amount) * GST1) / 100).ToString("0.00");
                GrdDespatch.Rows[i].Cells[32].Value = 0.00;
                CGST = CGST + ((_Amount) * GST) / 100;
                SGST = SGST + ((_Amount) * GST) / 100;
                IGST = IGST + ((_Amount) * GST1) / 100;
                UTGST = 0.00;
                _Tax = _Amount + Convert.ToDouble(GrdDespatch.Rows[i].Cells[26].Value) + Convert.ToDouble(GrdDespatch.Rows[i].Cells[28].Value) + Convert.ToDouble(GrdDespatch.Rows[i].Cells[30].Value) + Convert.ToDouble(GrdDespatch.Rows[i].Cells[32].Value);

            
                GrdDespatch.Rows[i].Cells[40].Value = _Tax;

                textBox2.Text = Convert.ToString(GrdDespatch.Rows[i].Cells[23].Value);

                textBox4.Text = Convert.ToString(_Tax);

            }

            GrdTaxDetails.Rows.Count = 1;
            if (CGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "CGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = CGST.ToString("0.00");
                 TxtCGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            }
            if (SGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "SGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SGST.ToString("0.00");
                TxtSGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            }
            if (IGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "IGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
                TxtIGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            }
            if (UTGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "UTGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
            }
            GrdTaxDetails[0, 0] = "Sl No";
            TxtTaxTotal.Text = _TotTax.ToString("0.00");
            SW.SWRowHeaderNocomp(GrdTaxDetails);
            Double NetAmt;
            if (TxtTaxTotal.Text == "") TxtTaxTotal.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            NetAmt = (Convert.ToDouble(TxtTaxTotal.Text) + Convert.ToDouble(TxtSubTotal.Text));
            TxtNetamt.Text = NetAmt.ToString("0.00");


        }

        private void FrmSubDc_KeyPress(object sender, KeyPressEventArgs e)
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

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
                else if (StrAction == "Delete")
                {
                    Type = "Delete";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                  //  _intIncNo = SW.SWGetMaxCode("Tbl_SCDcHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);

                    _intIncNo = SW.SWGetMaxCode("Tbl_SCDcHd", "IncNo", "","AccYear", SWOT_MFG.MdlAuto.StrAccYear,"");

                    string loc = (TxtLocationCode.Text).Substring(3, 1);



                    TxtDesMemoNo.Text = "SDC" + loc + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtDesMemoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    txttimenow.Text =SW.SWDateNow().ToString();
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtDesMemoDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtDesMemoDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    TxtDesMemoDate.Enabled = true;
                    TxtDesMemoDate.ReadOnly = false;
                    CmbDcType.Enabled = true;
                    TxtSubConCode.Focus();
                }
            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                   // _intIncNo = SW.SWGetMaxCode("Tbl_SCDcHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    _intIncNo = SW.SWGetMaxCode("Tbl_SCDcHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");

                    string loc = (TxtLocationCode.Text).Substring(3, 1);


                    TxtDesMemoNo.Text = "SDC" + loc + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    txttimenow.Text = SW.SWDateNow().ToString();
                }
            }
        }


        private void InsertTable(String Type)
        {
            string Amt;
            Double Amt1 = 0.00;
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();


            String a = Convert.ToString(SW.STGenAccYear().ToString());
            String b = Convert.ToString(a.Substring(2, 3).ToString());
            String c = Convert.ToString(a.Substring(7, 2).ToString());
            // TxtAccYear.Text = Convert.ToString((b + c).ToString());

            String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DesMemoNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("LayoutNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("POQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("PurchaseUom", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConversionQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemLength", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemWidth", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemThickness", typeof(String)));
            DtData.Columns.Add(new DataColumn("Weight", typeof(String)));
            DtData.Columns.Add(new DataColumn("Density", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("GRNNO", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Tax", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGST", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGST", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGST", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("UTGST", typeof(string)));
            DtData.Columns.Add(new DataColumn("UTGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(String)));

            DtData.Columns.Add(new DataColumn("BomRevision", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessRevision", typeof(string)));
            DtData.Columns.Add(new DataColumn("DueDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("MGrnNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MGrnItemcode", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperationPartNo", typeof(string)));

          

            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["DesMemoNo"] = Convert.ToString(com);
                DRow["JobCardNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells["JobcardNo"].Value);
                DRow["ItemCode"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ItemCode"].Value);
                DRow["ItemName"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ItemName"].Value);
                DRow["LayoutNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells["LayoutNo"].Value);
                DRow["POQuantity"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Qty"].Value);
                DRow["UOM"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Uom"].Value);
                DRow["PurchaseUom"] = Convert.ToString(GrdDespatch.Rows[i].Cells["PurchaseUom"].Value);
                DRow["ConversionQty"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ConvertQty"].Value);
                DRow["RetItemCode"] = Convert.ToString(GrdDespatch.Rows[i].Cells["RetItemCode"].Value);
                DRow["RetItemName"] = Convert.ToString(GrdDespatch.Rows[i].Cells["RetitemName"].Value);
                DRow["RetQuantity"] = Convert.ToString(GrdDespatch.Rows[i].Cells["RetQty"].Value);
                DRow["ItemLength"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Length"].Value);
                DRow["ItemWidth"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Width1"].Value);
                DRow["ItemThickness"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ThickNess"].Value);
                DRow["Weight"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Weight"].Value);
                DRow["Density"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Density"].Value);
                DRow["Rate"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Rate"].Value);
                DRow["Remarks"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Remarks"].Value);
                DRow["GRNNO"] = Convert.ToString(GrdDespatch.Rows[i].Cells["GRNNO"].Value);
                DRow["Amount"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Amount"].Value);
                DRow["Tax"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Tax"].Value);
                DRow["CGST"] = Convert.ToString(GrdDespatch.Rows[i].Cells["CGST"].Value);
                DRow["CGSTAmount"] = Convert.ToString(GrdDespatch.Rows[i].Cells["CGSTAmount"].Value);
                DRow["SGST"] = Convert.ToString(GrdDespatch.Rows[i].Cells["SGST"].Value);
                DRow["SGSTAmount"] = Convert.ToString(GrdDespatch.Rows[i].Cells["SGSTAmount"].Value);
                DRow["IGST"] = Convert.ToString(GrdDespatch.Rows[i].Cells["IGST"].Value);
                DRow["IGSTAmount"] = Convert.ToString(GrdDespatch.Rows[i].Cells["IGSTAmount"].Value);
                DRow["UTGST"] = Convert.ToString(GrdDespatch.Rows[i].Cells["UTGST"].Value);
                DRow["UTGSTAmount"] = Convert.ToString(GrdDespatch.Rows[i].Cells["UTGSTAmount"].Value);
                DRow["BomRevision"] = Convert.ToString(GrdDespatch.Rows[i].Cells["BomRevision"].Value);
                DRow["ProcessRevision"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ProcessRevision"].Value);
                DRow["MGrnNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells["MGrnNo"].Value);
                DRow["MGrnItemcode"] = Convert.ToString(GrdDespatch.Rows[i].Cells["MGrnItem"].Value);
                DRow["DueDate"] = Convert.ToString(GrdDespatch.Rows[i].Cells["DueDate"].Value);
                DRow["OperationPartNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells["OperationPartNo"].Value);
                DRow["TotalAmount"] = GrdDespatch.Rows[i].Cells[40].Value;
            
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            DtAllocate5 = DtData5;
            DtAllocate6 = DtData6;
            DtAllocate8 = DtData3;
            DtAllocate7 = DtData7;
            for (int i = 0; i < DtAllocate1.Rows.Count; i++)
            {
                Amt1 = Amt1 + Convert.ToDouble(DtAllocate1.Rows[i]["Amount"]);
            }
            Amt = Amt1.ToString();
            txtAmount.Text = SW.SWAmtToWord(Amt1.ToString());
            string ReworkVal = "";

            //if (ChkRework.Checked == true)
            //{
            //    ReworkVal = "1";
            //}
            //else
            //{
            //    ReworkVal = "0";
            //}

            ReworkVal = "0";
            DtInsert = BL.SCDc(Convert.ToString(com), TxtDesMemoDate.Text,
                  TxtAccYear.Text, _intIncNo,
              TxtSubConCode.Text
  , TxtSubConName.Text, txtSchNo.Text, TxtSchDate.Text, TxtSCPoNo.Text, TxtSCPoDate.Text, SWOT_MFG.MdlAuto.StrUserName,
              SW.SWDateNow(), Type, DtAllocate, DtAllocate1, DtAllocate2, TxtLocationCode.Text, CmbDcType.Text, ReworkVal,
              TxtVehicleNo.Text, txtAmount.Text, Amt, DtAllocate5, DtAllocate6, TxtDute.Text, TxtSubTotal.Text, TxtTaxTotal.Text, textBox4.Text,
              DtAllocate8, DtAllocate7, CmpStockType.Text, TxtCustomerCode.Text, txttimenow.Text, TxtRemarks.Text, TxtCGST.Text, TxtSGST.Text, TxtIGST.Text, textBox4.Text, TxtPlaceofdespatch.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("DC No : " + TxtDesMemoNo.Text + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                string DcNo = com;
                string DCType = CmbDcType.Text;
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                GrdOperation.Rows.Clear();
                DtData5.Rows.Clear();
                DtData6.Rows.Clear();
                GrdIssue.Rows.Clear();
                DtData7.Rows.Clear();
                DtAllocate7.Rows.Clear();
                GrdDespatch.Rows.Clear();
                GrdTray1.Rows.Clear();
                SW.SWCntrlsClear(this);
                if (DCType == "Shearing" || DCType == "Warehouse")
                {
                    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView frmrep = new FrmRptView("Reports\\ShearingSCDC.rpt", ("({Tbl_SCDcHd.DesMemoNo} = '") + DcNo + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();
                    }
                }
                else
                {
                    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView frmrep = new FrmRptView("Reports\\SCDC.rpt", ("({Tbl_SCDcHd.DesMemoNo} = '") + DcNo + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();
                    }
                }

                if (ChkReverseData("", "Tbl_MailProcess ", "TransactionName", "Subcontractor Dc", "", "", ""))
                {
                    if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        LoadReport();
                    }
                }

                SW.SetFunctionalrights("Stores", "Subcontractor DC");
                StrAction 
                    = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                CmbDcType.Text = "General";
                TxtLocationCode.Focus();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                txttimenow.Text = DateTime.Now.ToString("hh:mm tt");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SCDc":
                        SW.SWComSearch("USPS_SCDCCallsearch", "SCDc", "SCDc", SWOT_MFG.MdlAuto.StrAccYear, TxtSLocCode.Text, TxtFrom.Text, TxtTo.Text, TxtSJobCard.Text, TxtSSCCode.Text, "", "", "");
                        break;

                    case "SubContractor":
                        if (CmbDcType.Text != "Shearing")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "SubCotractorShearing", "SubContractor", TxtLocationCode.Text, "", "", "", "", "", "", "", "");

                        }
                        else
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "SubCotractorShearing1", "SubContractor", "", "", "", "", "", "", "", "", "");
                        }
                        break;

                    case "Sch":

                        SW.SWComSearch("USPS_SCDCCallsearch", "Schedule", "Sch", TxtSubConCode.Text, TxtSCPoNo.Text, SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "");

                        break;

                    case "SCPo":
                        SW.SWComSearch("USPS_SCDCCallsearch", "SubPo", "SCPo", TxtSubConCode.Text, TxtLocationCode.Text, txtSchNo.Text, "", "", "", "", "", "");
                        break;

                    case "JobCard":
                        if (CmbDcType.Text == "Subcontractor Item")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "JobCardSubcontractorItem", "JobCard", TxtSubConCode.Text, "", TxtLocationCode.Text, "", "", "", "", "", "");
                        }
                        else if (CmbDcType.Text == "NPD" || CmbDcType.Text == "Tool")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "JobCardNPDandTool", "JobCard", TxtSubConCode.Text, TxtSCPoNo.Text, TxtLocationCode.Text, "", "", "", "", "", "");

                        }
                        else if (CmbDcType.Text == "Discrete")
                        {
                            string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                            if (Sch == "1")
                            {

                                SW.SWComSearch("USPS_SCDCCallsearch", "JobCardDiscrete", "JobCard", TxtSCPoNo.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");
                            }
                            else
                            {
                                SW.SWComSearch("USPS_SCDCCallsearch", "JobCardDiscreteNEW", "JobCard", TxtSCPoNo.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");
                            }
                            //else
                            //{
                            //    SW.SWComSearch("USPS_SCDCCallsearch", "JobCardDiscrete", "JobCard", TxtSCPoNo.Text, "", "", "", "", "", "", "", "");
                            //}

                        }
                        else
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "JobCardEmt", "JobCard", TxtSubConCode.Text, TxtSCPoNo.Text, txtSchNo.Text,TxtLocationCode.Text, TXTSCItemcode.Text  , "", "", "", "");
                        }
                        break;

                    case "IssueItem":

                        if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Subcontractor Item")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemSubcontractor", "IssueItem", TxtSubConCode.Text, Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["OperationPartNo"].Value), "", "", "", "", "");

                        }
                        else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "NPD")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemNPD", "IssueItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "");
                        }
                        else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Discrete")
                        {

                            SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemDiscrete", "IssueItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "");
                        }
                        else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                        {
                            
                            
                            SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemSemiFinished", "IssueItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), TxtSCPoNo.Text, "", "", "", "", "", "");


                        }
                        else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Material" && CmbDcType.Text == "Discrete")
                        {
                            string category = SW.SWGet_NameTwo("CategoryCode", "T001_ToolBomDT", "InternalWoNo", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), "ItemCode", Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value));
                            if (category == "Assembly")
                            {
                                SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemMaterialDiscreteAssembly", "IssueItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "");
                            }
                            else
                            {
                                string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                                if (Sch == "1")
                                {
                                    SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemMaterialDiscrete", "IssueItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "");

                                }
                                else
                                {
                                    SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemMaterialDiscreteNew", "IssueItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "");
                                }
                            }
                        }
                        else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Material")
                        {

                            int RevNo = Convert.ToInt32(SW.SWGet_NameTwo("BomRevisionNo", "ViwJobcard", "SubAssJobCardNo", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), "SubItemCode", Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value)));
                            SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemMaterial", "IssueItem", RevNo.ToString(), Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", "", "", "", "");
                        }
                        // newly added Type -20062019
                        if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Project SC Rework Item")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemSubcontractor", "IssueItem", TxtSubConCode.Text, Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), "", "", "", "", "", "");
                        }
                        break;
                    case "RecItem":
                        SW.SWComSearch("USPS_SCDCCallsearch", "ReturnItem", "RecItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "", "");
                        break;
                    case "Tray":
                        SW.SWComSearch("USPS_SCDCCallsearch", "TrayCode", "Tray", "", "", "", "", "", "", "", "", "");
                        break;


                    case "ToolFlowProcess":
                        if (CmbDcType.Text == "Subcontractor Item")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "JobCardSubcontractorItemTool", "JobCard", TxtSubConCode.Text, "", "", "", "", "", "", "", "");
                        }
                        else if (CmbDcType.Text == "Discrete")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "IssueItemMaterialDiscrete", "IssueItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "");

                        }
                        break;

                    case "Operation":
                        int RowCount, preOpno;

                        if (CmbDcType.Text == "Subcontractor Item")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "OperationSubcontractor", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, TxtSCPoNo.Text, Convert.ToString(GrdDespatch.CurrentRow.Cells["OperationPartNo"].Value), "", "", "", "", "");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);

                        }
                        else if (CmbDcType.Text == "NPD")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "OperationSubcontractor", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, TxtSCPoNo.Text, "", "", "", "", "", "");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                        else if (CmbDcType.Text == "Discrete")
                        {
                            string category = SW.SWGet_NameTwo("CategoryCode", "T001_ToolBomDT", "InternalWoNo", Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value), "ItemCode", Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value));
                            if (category == "Assembly")
                            {
                                SW.SWComSearch("USPS_SCDCCallsearch", "OperationDiscreteAssembly", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, TOP, "", "", "", "", "", "");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.Show(this);
                            }
                            else
                            {
                                string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                                if (Sch == "1")
                                {
                                    SW.SWComSearch("USPS_SCDCCallsearch", "OperationDiscrete", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, TOP, "", "", "", "", "", "");

                                }
                                else
                                {
                                    SW.SWComSearch("USPS_SCDCCallsearch", "OperationDiscreteNEW", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, TOP, "", "", "", "", "", "");
                                }
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.Show(this);
                            }

                        }
                        //newly added To HEMADEVI A 20062019
                        else if (CmbDcType.Text == "Project SC Rework Item")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "OperationDiscreteNEW", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, "", "", "", "", "", "", "");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                        else
                        {
                            string issueGroupCode = "";
                            string issueItemCode = "";
                            int OpNo = 0;
                            if (DtAllocate1.Rows.Count > 0)
                            {
                                issueGroupCode = DtAllocate1.Rows[0]["GroupCode"].ToString();
                                issueItemCode = DtAllocate1.Rows[0]["IssueItemCode"].ToString();

                            }
                            if (issueGroupCode == "Semi Finished")
                            {
                                int row = GrdDespatch.CurrentRow.Index + 1;
                                if (DtData1.Rows.Count >= 1)
                                {
                                    int j = 0;
                                    j = DtData1.Rows.Count;
                                    if ((j > 0))
                                    {
                                        while ((j > 0))
                                        {
                                            if ((DtData1.Rows[j - 1]["JobCardNo"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) && DtData1.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) && DtData1.Rows[j - 1]["RowNo"].ToString() == row.ToString()))
                                            {
                                                OpNo = 0;
                                                RowCount = GrdOperation.RowCount;
                                                if (RowCount == 1) OpNo = Convert.ToInt32(SW.SWGet_Name("OpNo", "Tbl_FlowProcessDt", "RetItemCode", issueItemCode)) + 10;
                                                if ((RowCount > 1) && (GrdOperation.Rows.Count == GrdOperation.CurrentRow.Index + 1))
                                                {
                                                    OpNo = Convert.ToInt32(SW.SWGet_NameTwo("OpNo", "Tbl_FlowProcessDt", "ItemCode", TxtOpPartNo.Text, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value)));
                                                    OpNo = OpNo + 10;
                                                }
                                                SW.SWComSearch("USPS_SCDCCallsearch", "OperationSemi", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, TxtSCPoNo.Text, OpNo.ToString(), "", "", "", "", "");
                                                //SW.SWComSearch("select distinct a.OperationCode,a.OperationName,a.Rate,isnull(a.ColorName,'') ColorName,a.OpNo from viwScDcinnerOperation a where a.RevNo in (select max(revNo) from Tbl_SubOpMap where  SubContractCode='" + TxtSubConCode.Text + "' and ProductCode='" + TxtOpPartNo.Text + "') and a.SCCode='" + TxtSubConCode.Text + "' and a.ItemCode='" + TxtOpPartNo.Text + "' and a.PoNo='" + TxtSCPoNo.Text + "' and a.OpNo='" + OpNo + "'", "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "a.Rate", "Rate", "a.ColorName", "Color Name", "a.OpNo", "OP No", "", "", "", "", "a.OpNo", 0, "");
                                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                                FrmV.Show(this);
                                                j -= DtData1.Rows.Count;
                                            }
                                            j -= 1;
                                        }
                                    }

                                }

                            }
                            else
                            {

                                int row = GrdDespatch.CurrentRow.Index + 1;
                                if (DtData1.Rows.Count >= 1)
                                {
                                    int j = 0;
                                    j = DtData1.Rows.Count;
                                    if ((j > 0))
                                    {
                                        while ((j > 0))
                                        {
                                            if ((DtData1.Rows[j - 1]["JobCardNo"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) && DtData1.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) && DtData1.Rows[j - 1]["RowNo"].ToString() == row.ToString()))
                                            {
                                                OpNo = 0;
                                                RowCount = GrdOperation.RowCount;
                                                if (RowCount == 1) OpNo = 10;
                                                if ((RowCount > 1) && (GrdOperation.Rows.Count == GrdOperation.CurrentRow.Index + 1))
                                                {
                                                    OpNo = Convert.ToInt32(SW.SWGet_NameTwo("OpNo", "Tbl_FlowProcessDt", "ItemCode", TxtOpPartNo.Text, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value)));
                                                    OpNo = OpNo + 10;
                                                }
                                                SW.SWComSearch("USPS_SCDCCallsearch", "OperationSemi", "Operation", TxtSubConCode.Text, TxtOpPartNo.Text, TxtSCPoNo.Text, OpNo.ToString(), "", "", "", "", "");
                                                //SW.SWComSearch("select distinct a.OperationCode,a.OperationName,a.Rate,isnull(a.ColorName,'') ColorName,a.OpNo from viwScDcinnerOperation a where a.RevNo in (select max(revNo) from Tbl_SubOpMap where  SubContractCode='" + TxtSubConCode.Text + "' and ProductCode='" + TxtOpPartNo.Text + "') and a.SCCode='" + TxtSubConCode.Text + "' and a.ItemCode='" + TxtOpPartNo.Text + "' and a.PoNo='" + TxtSCPoNo.Text + "'and a.OpNo='" + OpNo + "'", "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "a.Rate", "Rate", "a.ColorName", "Color Name", "a.OpNo", "OP No", "", "", "", "", "a.OpNo", 0, "");
                                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                                FrmV.Show(this);
                                                j -= DtData1.Rows.Count;
                                            }
                                            j -= 1;
                                        }
                                    }

                                }

                                // SW.SWComSearch("select distinct a.OperationCode,a.OperationName,a.Rate,isnull(a.ColorName,'') ColorName,a.OpNo from viwScDcinnerOperation a where a.RevNo in (select max(revNo) from Tbl_SubOpMap where  SubContractCode='" + TxtSubConCode.Text + "' and ProductCode='" + TxtOpPartNo.Text + "') and a.SCCode='" + TxtSubConCode.Text + "' and a.ItemCode='" + TxtOpPartNo.Text + "' and a.PoNo='" + TxtSCPoNo.Text + "'", "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "a.Rate", "Rate", "a.ColorName", "Color Name", "a.OpNo", "OP No", "", "", "", "", "a.OpNo", 0, "");
                            }
                            //SW.SWComSearch("select distinct a.OperationCode,b.OperationName,a.Rate from Tbl_SCPoOp a,Tbl_Operation b,Tbl_SCPOHd c,Tbl_SubOpMap d  where a.PONo=c.PONo and a.OperationCode=b.OperationCode and b.OperationCode=d.OperationCode and c.SCCode='" + TxtSubConCode.Text + "' and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "'", "Operation", "a.OperationCode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "a.Rate", "Rate", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
                        SW.SWComSearch("USPS_SCDCCallsearch", "LocationCode", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;

                    case "Place Of Despatch":
                        SW.SWComSearch("USPS_SCDCCallsearch", "Place Of Despatch", "Place Of Despatch", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    case "CustomerCode":
                        SW.SWComSearch("USPS_SCDCCallsearch", "CustomerCode", "CustomerCode", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                        
                    case "Item":
                        SW.SWComSearch("USPS_SCDCCallsearch", "ItemCode", "Item", TxtLocationCode.Text, TxtSCPoNo.Text, "", "", "", "", "", "", "");
                        break;

                    case "RetItem":
                        SW.SWComSearch("USPS_SCDCCallsearch", "RetItem", "RetItem", Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "", "");
                        break;

                    case "IssItem":
                        SW.SWComSearch("USPS_SCDCCallsearch", "IssItem", "IssItem", TxtIssPartCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "SSCName":
                        SW.SWComSearch("USPS_SCDCCallsearch", "SSCName", "SSCName", TxtSLocCode.Text, TxtSDesMemoNo.Text, TxtFrom.Text, TxtTo.Text, TxtSJobCard.Text, "", "", "", "");
                        break;

                    case "SLocation":
                        SW.SWComSearch("USPS_SCDCCallsearch", "SLocation", "SLocation", "", "", "", "", "", "", "", "", "");
                        break;

                    case "SJobCard":
                        SW.SWComSearch("USPS_SCDCCallsearch", "SJobCard", "SJobCard", TxtSLocCode.Text, TxtSSCCode.Text, TxtFrom.Text, TxtTo.Text, TxtSDesMemoNo.Text, "", "", "", "");
                        break;

                    case "Sheet":
                        if (CmbDcType.Text == "Shearing")
                        {
                            if (CmpStockType.Text == "InHouse")
                            {
                                SW.SWComSearch("USPS_SCDCCallsearch", "SheetShearing", "Sheet", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                            }
                            else
                            {
                                SW.SWComSearch("USPS_SCDCCallsearch", "SheetShearingCustomer", "Sheet", TxtCustomerCode.Text,"", "", "", "", "", "", "", "");
                            }

                        }
                        else if (CmbDcType.Text == "Warehouse")
                        {
                            SW.SWComSearch("USPS_SCDCCallsearch", "SheetWarehouse", "Sheet", "", "", "", "", "", "", "", "", "");
                        }
                        break;

                    case "Laser":

                        SW.SWComSearch("USPS_SCDCCallsearch", "Laser", "Laser", TxtLocationCode.Text, CmbDcType.Text, "", "", "", "", "", "", "");
                        break;

                    case "InnerItem":
                        SW.SWComSearch("USPS_SCDCCallsearch", "InnerItem", "InnerItem", TxtSubConCode.Text, Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value), TxtSCPoNo.Text, "", "", "", "", "", "");
                        break;
                    case "ScrapCode":
                        SW.SWComSearch("USPS_SCDCCallsearch", "ScrapCode", "ScrapCode", TxtStandard.Text, txtGrade.Text, TxtThickness.Text, "", "", "", "", "", "");

                        break;
                    case "InnerItemFG":
                        SW.SWComSearch("USPS_SCDCCallsearch", "InnerItemFG", "InnerItemFG", "", "", "", "", "", "", "", "", "");
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SCDc":
                        TxtSDesMemoNo.Text = FrmViewNew.listvar;
                        break;
                    case "ScrapCode":
                        TxtScrapCode.Text = FrmViewNew.listvar;
                        TxtScrapItemName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "CustomerCode":
                        TxtCustomerCode.Text = FrmViewNew.listvar;
                        TxtCustomerName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        TxtPlaceofdespatch.Text = FrmViewNew.listvar;
                        TxtSubConCode.Text = "";
                        TxtSubConName.Text = "";
                        TxtSCPoDate.Text = "";
                        TxtSCPoNo.Text = "";
                        GrdDespatch.Rows.Clear();
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        if (TxtSubConCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubConCode.Text);
                        }
                        //CmbDcType.Text = "";
                        TxtSubConCode.Focus();
                        break;
                    case "Place Of Despatch":
                        TxtPlaceofdespatch.Text = FrmViewNew.listvar;
                        TxtSubConCode.Text = "";
                        TxtSubConName.Text = "";
                        TxtSCPoDate.Text = "";
                        TxtSCPoNo.Text = "";
                        GrdDespatch.Rows.Clear();
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        if (TxtSubConCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubConCode.Text);
                        }
                        //CmbDcType.Text = "";
                        TxtSubConCode.Focus();
                        break;



                    case "ToolFlowProcess":
                        int RowCountT = GrdDespatch.RowCount;

                        if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCountT)
                        {
                            if (CmbDcType.Text == "Subcontractor Item")
                            {
                                if (SW.SWGridCheckReaptedTwo(GrdDespatch, FrmViewNew.listvar, FrmViewNew.ListSubVar, 0, 1))
                                {
                                    RowCountT = GrdDespatch.RowCount;
                                    GrdDespatch.Rows.Add();
                                    GrdDespatch.Rows[RowCountT - 1].Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                    GrdDespatch.Rows[RowCountT - 1].Cells["ItemCode"].Value = FrmViewNew.ListSubVar;
                                    GrdDespatch.Rows[RowCountT - 1].Cells["ItemName"].Value = FrmViewNew.ListSubVar1;
                                    GrdDespatch.Rows[RowCountT - 1].Cells["CustPartNo"].Value = FrmViewNew.ListSubVar3;
                                    GrdDespatch.Rows[RowCountT - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar2;
                                    GrdDespatch.Rows[RowCountT - 1].Cells["BomRevision"].Value = SW.SWGet_Name("BomRevisionNo", "Tbl_JobCard", "JobCardNo", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCountT - 1].Cells["ProcessRevision"].Value = SW.SWGet_Name("ProcessRevisionNo", "Tbl_JobCard", "JobCardNo", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCountT - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar);


                                }
                                else
                                {
                                    MessageBox.Show("JobCard No Already Exists", SW.strCompanyName);
                                }
                            }
                         
                        }

                        DataTable DtT = BL.SelectSCDc("", "JCPendingDetails", TxtLocationCode.Text, TxtSubConCode.Text, FrmViewNew.listvar, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        if (DtT.Rows.Count > 0)
                        {
                            PopUp PP = new PopUp();
                            PP.Data(DtT, this, "Subcontractor DC", null);
                            PP.Text = "JobCard Pending Details";
                            PP.ShowDialog();
                        }
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmViewNew.listvar;
                        TxtSLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "SSCName":
                        TxtSSCCode.Text = FrmViewNew.listvar;
                        TxtSSCName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "SJobCard":
                        TxtSJobCard.Text = FrmViewNew.listvar;
                        break;
                    case "SubContractor":
                        TxtVehicleNo.Clear();
                        TxtSchDate.Clear();
                        GrdDespatch.Rows.Clear();
                        TxtSubConCode.Text = FrmViewNew.listvar;
                        TxtSubConName.Text = FrmViewNew.ListSubVar;

                        if (TxtLocationCode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        }
                        if (TxtSubConCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubConCode.Text);
                        }
                        break;
                    case "Sch":
                        txtSchNo.Text = FrmViewNew.listvar;

                        if (Convert.ToString(FrmViewNew.ListSubVar) == "" || Convert.ToString(FrmViewNew.ListSubVar) == null)
                        {
                            TxtSchDate.Text = "";
                        }
                        else
                        {
                            TxtSchDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        }
                        //TxtSchDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        TxtSCPoNo.Text = FrmViewNew.ListSubVar1;
                        if (Convert.ToString(FrmViewNew.ListSubVar2) == "" || Convert.ToString(FrmViewNew.ListSubVar2) == null)
                        {
                            TxtSCPoDate.Text = "";
                        }
                        else
                        {
                            TxtSCPoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar2).ToString("dd/MM/yyyy");
                        }
                        //TxtSCPoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar2).ToString("dd/MM/yyyy");
                        GrdDespatch.Focus();
                        break;
                    case "SCPo":
                        if (CmbDcType.Text == "WithOut JobCard")
                        {
                            TxtSCPoNo.Text = FrmViewNew.listvar;
                            TxtSCPoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");

                        }
                        else
                        {
                            TxtSCPoNo.Text = FrmViewNew.listvar;
                            TxtSCPoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                            TXTSCItemcode.Text = FrmViewNew.ListSubVar1;
                            GrdDespatch.Focus();
                        }

                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        GrdOperation.Rows.Clear();
                        DtData5.Rows.Clear();
                        DtData6.Rows.Clear();
                        GrdIssue.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        break;
                    case "JobCard":
                        int RowCount = GrdDespatch.RowCount;

                        if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (CmbDcType.Text == "Discrete")
                            {
                                if (SW.SWGridCheckReaptedTwo(GrdDespatch, FrmViewNew.listvar, FrmViewNew.ListSubVar, 0, 1))
                                {
                                    RowCount = GrdDespatch.RowCount;
                                    GrdDespatch.Rows.Add();
                                    GrdDespatch.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmViewNew.ListSubVar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = FrmViewNew.ListSubVar1;
                                    GrdDespatch.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmViewNew.ListSubVar3;
                                    GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar2;
                                    GrdDespatch.Rows[RowCount - 1].Cells["BomRevision"].Value = SW.SWGet_Name("BomRevisionNo", "Tbl_JobCard", "JobCardNo", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["ProcessRevision"].Value = SW.SWGet_Name("ProcessRevisionNo", "Tbl_JobCard", "JobCardNo", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["OperationPartNo"].Value = FrmViewNew.ListSubVar4;
                                      
                                    //DataSet DS = new DataSet();
                                    //DS = BL.SelectStockOutwardDS(FrmViewNew.listvar, "GRNNo", "", FrmViewNew.ListSubVar, FrmViewNew.listvar, "", "", "", "");
                                    //if (DS.Tables[0].Rows.Count > 0)
                                    //{

                                    //    GrdDespatch.Rows[RowCount - 1].Cells["GRNNO"].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                    //}


                                }
                                else
                                {
                                    MessageBox.Show("JobCard No Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdDespatch, FrmViewNew.listvar, 0))
                                {
                                    RowCount = GrdDespatch.RowCount;
                                    GrdDespatch.Rows.Add();
                                    GrdDespatch.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmViewNew.ListSubVar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = FrmViewNew.ListSubVar1;
                                    GrdDespatch.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmViewNew.ListSubVar3;
                                    GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar2;
                                    GrdDespatch.Rows[RowCount - 1].Cells["BomRevision"].Value = SW.SWGet_Name("BomRevisionNo", "Tbl_JobCard", "JobCardNo", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["ProcessRevision"].Value = SW.SWGet_Name("ProcessRevisionNo", "Tbl_JobCard", "JobCardNo", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["OperationPartNo"].Value = FrmViewNew.ListSubVar4;


                                    //DataSet DS = new DataSet();
                                    //DS = BL.SelectStockOutwardDS(FrmViewNew.listvar, "GRNNo", "", FrmViewNew.ListSubVar, FrmViewNew.listvar, "", "", "", "");
                                    //if (DS.Tables[0].Rows.Count > 0)
                                    //{

                                    //    GrdDespatch.Rows[RowCount - 1].Cells["GRNNO"].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                    //}


                                }
                                else
                                {
                                    MessageBox.Show("JobCard No Already Exists", SW.strCompanyName);
                                }
                            }
                        }

                        DataTable Dt2 = BL.SelectSCDc("", "JCPendingDetails", TxtLocationCode.Text, TxtSubConCode.Text, FrmViewNew.listvar, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        if (Dt2.Rows.Count > 0)
                        {
                            PopUp PP = new PopUp();
                            PP.Data(Dt2, this, "Subcontractor DC", null);
                            PP.Text = "JobCard Pending Details";
                            PP.ShowDialog();
                        }
                        break;
                    case "Item":
                        if (CmbDcType.Text == "WithOut JobCard")
                        {
                            RowCount = GrdDespatch.RowCount;
                            if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdDespatch, FrmViewNew.listvar, 1))
                                {
                                    RowCount = GrdDespatch.RowCount;
                                    GrdDespatch.Rows.Add();
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmViewNew.listvar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["Qty"].Value = FrmViewNew.ListSubVar1;
                                    GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar2;
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["RetItemCode"].Value = FrmViewNew.listvar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["RetitemName"].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", FrmViewNew.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["ConvertQty"].Selected = true;
                                    GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells["ConvertQty"];
                                }
                                else
                                {
                                    MessageBox.Show("Item Code Is Already Exists", SW.strCompanyName);
                                }
                            }

                        }
                        break;
                    case "RetItem":
                        if (CmbDcType.Text == "WithOut JobCard")
                        {
                            if (!String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value)) || !String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)))
                            {
                                if (SW.SWGridCheckReapted(GrdDespatch, FrmViewNew.listvar, 8))
                                {
                                    GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = FrmViewNew.listvar;
                                    GrdDespatch.CurrentRow.Cells["RetitemName"].Value = FrmViewNew.ListSubVar;
                                    GrdDespatch.CurrentRow.Cells["RetQty"].Selected = true;
                                    GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["RetQty"];
                                }
                                else
                                {
                                    MessageBox.Show("Item Code Is Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        break;
                    case "RecItem":
                        if (!String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value)) || !String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)))
                        {
                            if (SW.SWGridCheckReapted(GrdDespatch, FrmViewNew.listvar, 8))
                            {
                                GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = FrmViewNew.listvar;
                                GrdDespatch.CurrentRow.Cells["RetitemName"].Value = FrmViewNew.ListSubVar;
                                GrdDespatch.CurrentRow.Cells["RetQty"].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["RetQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Is Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Tray":

                        if (SW.SWGridCheckReapted(GrdTray1, FrmViewNew.listvar, 0))
                        {
                            RowCount = GrdTray1.RowCount;
                            GrdTray1.Rows.Add();
                            GrdTray1.Rows[RowCount - 1].Cells["TrayCode"].Value = FrmViewNew.listvar;
                            GrdTray1.Rows[RowCount - 1].Cells["TrayName"].Value = FrmViewNew.ListSubVar;
                            GrdTray1.Rows[RowCount - 1].Cells["Quantity"].Value = "1";
                            //GrdDespatch.CurrentRow.Cells["RetQty"].Selected = true;
                            //GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["RetQty"];
                        }
                        else
                        {
                            MessageBox.Show("Tray Code Is Already Exists", SW.strCompanyName);
                        }

                        break;

                    case "IssueItem":
                        String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                        String[] sps1;
                        sps1 = sp1.Split("-".ToCharArray());
                        if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                        {
                            Double OpNo = 0;
                            OpNo = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", sp1, "RetItemCode", FrmViewNew.listvar, "", ""));
                            RowCount = GrdIssue.RowCount;
                            if ((GrdIssue.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                //if (SW.SWGridCheckReapted(GrdIssue, SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sps1[0], "OpNo", (OpNo - 10).ToString(), "", ""), 1))

                                if (SW.SWGridCheckReapted(GrdIssue, FrmViewNew.listvar, 1))
                                {
                                    RowCount = GrdIssue.RowCount;
                                    GrdIssue.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.listvar;    // SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "PartCode", sps1[0], "OpNo", (OpNo - 10).ToString(), "", "");
                                    GrdIssue.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar; // SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "PartCode", sps1[0], "OpNo", (OpNo - 10).ToString(), "", "");
                                    GrdIssue.Rows[RowCount - 1].Cells[3].Value = "1";
                                    GrdIssue.Rows[RowCount - 1].Cells[5].Value = FrmViewNew.ListSubVar1;
                                    GrdIssue.Rows[RowCount - 1].Cells[7].Value = "NOS";
                                    GrdIssue.Rows[RowCount - 1].Cells[12].Value = FrmViewNew.ListSubVar2;
                                    DataSet DS = new DataSet();

                                    DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtIssPartCode.Text, Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value), FrmViewNew.listvar, TxtSCPoNo.Text, "", Dtcheck);
                                    if (DS.Tables[0].Rows.Count > 0)
                                    {


                                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                                        {
                                     

                                            GrdIssue.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Rate"].ToString();

                                            
                                        }

                                    }
                                    Decimal iss;
                                    iss = (1 * Convert.ToDecimal(GrdIssue.Rows[RowCount - 1].Cells[5].Value));
                                    TOP = FrmViewNew.ListSubVar3;
                                    GrdIssue.Rows[RowCount - 1].Cells[6].Value = iss.ToString();
                                    GrdIssue.Rows[RowCount - 1].Cells[6].Selected = true;
                                    GrdIssue.CurrentCell = GrdIssue.Rows[RowCount - 1].Cells[6];
                                }
                                else
                                {
                                    MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                //if (SW.SWGridCheckReapted(GrdIssue, SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpNo", (OpNo - 10).ToString(), "", ""), 1))
                                if (SW.SWGridCheckReapted(GrdIssue, FrmViewNew.listvar, 1))
                                {
                                    GrdIssue.CurrentRow.Cells[1].Value = FrmViewNew.listvar; // SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                                    GrdIssue.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar; // SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                                    GrdIssue.CurrentRow.Cells[3].Value = "1";
                                    GrdIssue.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                    GrdIssue.CurrentRow.Cells[7].Value = "NOS";
                                    GrdIssue.CurrentRow.Cells[12].Value = FrmViewNew.ListSubVar2;

                                    DataSet DS = new DataSet();

                                    DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtIssPartCode.Text, Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value), FrmViewNew.listvar, TxtSCPoNo.Text, "", Dtcheck);
                                    if (DS.Tables[0].Rows.Count > 0)
                                    {


                                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                                        {
                                            

                                            GrdIssue.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Rate"].ToString();

                                          
                                        }

                                    }
                                    Decimal iss;
                                    iss = (1 * Convert.ToDecimal(GrdIssue.CurrentRow.Cells[5].Value));
                                    TOP = FrmViewNew.ListSubVar3;
                                    GrdIssue.CurrentRow.Cells[6].Value = iss.ToString();
                                    GrdIssue.CurrentRow.Cells[6].Selected = true;
                                    GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[6];
                                }
                                else
                                {
                                    MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Material")
                        {
                            RowCount = GrdIssue.RowCount;
                            if ((GrdIssue.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdIssue, FrmViewNew.listvar, 1))
                                {
                                    RowCount = GrdIssue.RowCount;
                                    GrdIssue.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.listvar;
                                    GrdIssue.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar;
                                    GrdIssue.Rows[RowCount - 1].Cells[3].Value = FrmViewNew.ListSubVar1;
                                    GrdIssue.Rows[RowCount - 1].Cells[5].Value = FrmViewNew.ListSubVar2;
                                    GrdIssue.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_Name("Uom", "ViwItemAllDetails", "ItemCode", FrmViewNew.listvar);
                                    GrdIssue.Rows[RowCount - 1].Cells[12].Value = FrmViewNew.ListSubVar3;

                                    //double NCPB = 1;
                                    //NCPB = Convert.ToDouble(FrmViewNew.ListSubVar3);
                                    ////NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", sp1, "MaterialCode", FrmViewNew.listvar, "revno", GrdDespatch.CurrentRow.Cells["BomRevision"].Value.ToString()));
                                    //if (NCPB == 0)
                                    //{
                                    //    NCPB = 1;
                                    //}
                                    DataSet DS = new DataSet();

                                    DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtIssPartCode.Text, Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value), FrmViewNew.listvar, TxtSCPoNo.Text, "", Dtcheck);
                                    if (DS.Tables[0].Rows.Count > 0)
                                    {


                                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                                        {

                                            GrdIssue.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Rate"].ToString();

                                       
                                        }

                                    }

                                    Decimal iss;
                                    iss = (Convert.ToDecimal(GrdIssue.Rows[RowCount - 1].Cells[3].Value) * Convert.ToDecimal(GrdIssue.Rows[RowCount - 1].Cells[5].Value));
                                    double NCPB = 1;
                                    if (CmbDcType.Text != "Discrete")
                                    {
                                        GrdIssue.Rows[RowCount - 1].Cells[12].Value = FrmViewNew.ListSubVar3;
                                        NCPB = Convert.ToDouble(FrmViewNew.ListSubVar3);
                                        //  NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", sp1, "MaterialCode", FrmViewNew.listvar, "revno", GrdDespatch.CurrentRow.Cells["BomRevision"].Value.ToString()));
                                        if (NCPB == 0)
                                        {
                                            NCPB = 1;
                                        }
                                        GrdIssue.CurrentRow.Cells[10].Value = (Convert.ToDouble(iss) * NCPB).ToString();
                                    }
                                    else
                                    {
                                        TOP = FrmViewNew.ListSubVar3;
                                        GrdIssue.CurrentRow.Cells[10].Value = (Convert.ToDouble(iss)).ToString();
                                        GrdIssue.CurrentRow.Cells[12].Value = "0.00";
                                    }

                                    //double AlternateNCPB = 1;
                                    //AlternateNCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BomAlternateItem", "PartCode", sp1, "AlterMaterialCode", FrmViewNew.listvar, "", ""));
                                    //if (AlternateNCPB == 0)
                                    //{
                                    //    AlternateNCPB = 1;
                                    //}
                                    //if (AlternateNCPB > 0)
                                    //{
                                    //    NCPB = AlternateNCPB;
                                    //}
                                    //Decimal iss;
                                    //iss = (Convert.ToDecimal(GrdIssue.Rows[RowCount - 1].Cells[3].Value) * Convert.ToDecimal(GrdIssue.Rows[RowCount - 1].Cells[5].Value));
                                    GrdIssue.Rows[RowCount - 1].Cells[6].Value = iss.ToString();
                                    GrdIssue.Rows[RowCount - 1].Cells[6].Selected = true;
                                    GrdIssue.CurrentCell = GrdIssue.Rows[RowCount - 1].Cells[6];
                                    GrdIssue.Rows[RowCount - 1].Cells[10].Value = (Convert.ToDouble(iss) * NCPB).ToString();
                                }
                                else
                                {
                                    MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdIssue, FrmViewNew.listvar, 1))
                                {
                                    GrdIssue.CurrentRow.Cells[1].Value = FrmViewNew.listvar;
                                    GrdIssue.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar;
                                    GrdIssue.CurrentRow.Cells[3].Value = FrmViewNew.ListSubVar1;
                                    GrdIssue.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar2;
                                    GrdIssue.CurrentRow.Cells[7].Value = SW.SWGet_Name("Uom", "ViwItemAllDetails", "ItemCode", FrmViewNew.listvar);
                                    GrdIssue.CurrentRow.Cells[12].Value = FrmViewNew.ListSubVar3;
                                    //Decimal iss;
                                    ////iss = (Convert.ToDecimal(GrdIssue.CurrentRow.Cells[3].Value) * Convert.ToDecimal(GrdIssue.CurrentRow.Cells[5].Value));
                                    //iss = (Convert.ToDecimal(GrdIssue.CurrentRow.Cells[5].Value));
                                    DataSet DS = new DataSet();

                                    DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtIssPartCode.Text, Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value), FrmViewNew.listvar, TxtSCPoNo.Text, "", Dtcheck);
                                    if (DS.Tables[0].Rows.Count > 0)
                                    {


                                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                                        {
                                            GrdIssue.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Rate"].ToString();

                                          
                                        }

                                    }
                                    Decimal iss;
                                    iss = (Convert.ToDecimal(GrdIssue.CurrentRow.Cells[3].Value) * Convert.ToDecimal(GrdIssue.CurrentRow.Cells[5].Value));
                                   // iss = (Convert.ToDecimal(GrdIssue.CurrentRow.Cells[5].Value)); 
                                    double NCPB = 1;
                                    if (CmbDcType.Text != "Discrete")
                                    {
                                        GrdIssue.CurrentRow.Cells[12].Value = FrmViewNew.ListSubVar3;
                                        NCPB = Convert.ToDouble(FrmViewNew.ListSubVar3);
                                        //  NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", sp1, "MaterialCode", FrmViewNew.listvar, "revno", GrdDespatch.CurrentRow.Cells["BomRevision"].Value.ToString()));
                                        if (NCPB == 0)
                                        {
                                            NCPB = 1;
                                        }
                                        GrdIssue.CurrentRow.Cells[10].Value = (Convert.ToDouble(iss) * NCPB).ToString();
                                    }
                                    else
                                    {
                                        TOP = FrmViewNew.ListSubVar3;
                                        GrdIssue.CurrentRow.Cells[10].Value = (Convert.ToDouble(iss)).ToString();
                                        GrdIssue.CurrentRow.Cells[12].Value = "0.00";
                                    }



                                    //  double NCPB = 1;
                                    //  NCPB = Convert.ToDouble(FrmViewNew.ListSubVar3);
                                    ////  NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", sp1, "MaterialCode", FrmViewNew.listvar, "revno", GrdDespatch.CurrentRow.Cells["BomRevision"].Value.ToString()));
                                    //  if (NCPB == 0)
                                    //  {
                                    //      NCPB = 1;
                                    //  }
                                    //double AlternateNCPB = 1;
                                    //AlternateNCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BomAlternateItem", "PartCode", sp1, "AlterMaterialCode", FrmViewNew.listvar, "", ""));
                                    //if (AlternateNCPB == 0)
                                    //{
                                    //    AlternateNCPB = 1;
                                    //}
                                    //if (AlternateNCPB > 0)
                                    //{
                                    //    NCPB = AlternateNCPB;
                                    //}
                                    GrdIssue.CurrentRow.Cells[6].Value = iss.ToString();
                                    GrdIssue.CurrentRow.Cells[6].Selected = true;
                                    GrdIssue.CurrentRow.Cells[10].Value = (Convert.ToDouble(iss) * NCPB).ToString();
                                    // GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[6];

                                }
                                else
                                {
                                    MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                                }
                            }



                        }
                        break;
                    case "IssItem":
                        if (CmbDcType.Text == "WithOut JobCard")
                        {
                            RowCount = GrdIssue.RowCount;
                            if ((GrdIssue.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdIssue, FrmViewNew.listvar, 1))
                                {
                                    RowCount = GrdIssue.RowCount;
                                    GrdIssue.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.listvar;
                                    GrdIssue.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar;
                                    GrdIssue.Rows[RowCount - 1].Cells[7].Value = FrmViewNew.ListSubVar1;

                                    GrdIssue.Rows[RowCount - 1].Cells[6].Selected = true;
                                    GrdIssue.CurrentCell = GrdIssue.Rows[RowCount - 1].Cells[6];
                                }
                                else
                                {
                                    MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdIssue, FrmViewNew.listvar, 1))
                                {
                                    GrdIssue.CurrentRow.Cells[1].Value = FrmViewNew.listvar;
                                    GrdIssue.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar;
                                    GrdIssue.CurrentRow.Cells[7].Value = FrmViewNew.ListSubVar1;
                                    GrdIssue.CurrentRow.Cells[6].Selected = true;
                                    GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[6];
                                }
                                else
                                {
                                    MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        break;
                    case "Operation":
                        RowCount = GrdOperation.RowCount;
                        if ((GrdOperation.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdOperation, FrmViewNew.listvar, 0))
                            {
                                RowCount = GrdOperation.RowCount;
                                GrdOperation.Rows.Add();
                                GrdOperation.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GrdOperation.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdOperation.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar1;
                                if (CmbDcType.Text != "Discrete")
                                {
                                    GrdOperation.Rows[RowCount - 1].Cells[3].Value = FrmViewNew.ListSubVar2;
                                    GrdOperation.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("ColorName", "Tbl_Color", "ColorName", FrmViewNew.ListSubVar2);
                                    GrdOperation.Rows[RowCount - 1].Cells[5].Value = FrmViewNew.ListSubVar3;
                                }
                                else
                                {
                                    GrdOperation.Rows[RowCount - 1].Cells[3].Value = "";
                                    GrdOperation.Rows[RowCount - 1].Cells[4].Value = "";
                                    GrdOperation.Rows[RowCount - 1].Cells[5].Value = "";
                                }
                                //GrdOperation.Rows[RowCount - 1].Cells[3].Value = FrmViewNew.ListSubVar2;
                                //GrdOperation.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("ColorName", "Tbl_Color", "ColorName", FrmViewNew.ListSubVar2);
                                GrdOperation.Rows[RowCount].Cells[0].Selected = true;
                                GrdOperation.CurrentCell = GrdOperation.Rows[RowCount].Cells[0];
                            }
                            else
                            {
                                MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdOperation, FrmViewNew.listvar, 0))
                            {
                                GrdOperation.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                GrdOperation.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdOperation.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar1;
                                if (CmbDcType.Text != "Discrete")
                                {
                                    GrdOperation.CurrentRow.Cells[3].Value = FrmViewNew.ListSubVar2;
                                    GrdOperation.CurrentRow.Cells[4].Value = SW.SWGet_Name("ColorCode", "Tbl_Color", "ColorCode", FrmViewNew.ListSubVar2);
                                    GrdOperation.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar3;
                                }
                                else
                                {
                                    GrdOperation.CurrentRow.Cells[3].Value = "";
                                    GrdOperation.CurrentRow.Cells[4].Value = "";
                                    GrdOperation.CurrentRow.Cells[5].Value = "";
                                }
                                //GrdOperation.CurrentRow.Cells[3].Value = FrmViewNew.ListSubVar2;
                                //GrdOperation.CurrentRow.Cells[4].Value = SW.SWGet_Name("ColorCode", "Tbl_Color", "ColorCode", FrmViewNew.ListSubVar2);
                                GrdOperation.CurrentRow.Cells[0].Selected = true;
                                GrdOperation.CurrentCell = GrdOperation.CurrentRow.Cells[0];
                            }
                            else
                            {
                                MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Sheet":
                        RowCount = GrdDespatch.RowCount;
                        if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdDespatch, FrmViewNew.listvar, FrmViewNew.ListSubVar4, FrmViewNew.ListSubVar5, 1, 35, 36))
                            {
                                RowCount = GrdDespatch.RowCount;
                                GrdDespatch.Rows.Add();
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmViewNew.listvar;
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = FrmViewNew.ListSubVar;
                                GrdDespatch.Rows[RowCount - 1].Cells["CustPartNo"].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar1;
                                GrdDespatch.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells["Length"].Value = FrmViewNew.ListSubVar2;
                                GrdDespatch.Rows[RowCount - 1].Cells["Width1"].Value = FrmViewNew.ListSubVar3;
                                GrdDespatch.Rows[RowCount - 1].Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmViewNew.listvar, Convert.ToDouble(GrdDespatch.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdDespatch.Rows[RowCount - 1].Cells["Weight"].Value = Weight;
                                GrdDespatch.Rows[RowCount - 1].Cells["Qty"].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells["Qty"];
                                GrdDespatch.Rows[RowCount - 1].Cells["LayoutNo"].Value = "";

                                GrdDespatch.Rows[RowCount - 1].Cells["MGrnNo"].Value = FrmViewNew.ListSubVar4;
                                GrdDespatch.Rows[RowCount - 1].Cells["MGrnItem"].Value = FrmViewNew.ListSubVar5;
                                GrdDespatch.Rows[RowCount - 1].Cells["Qty"].Value = FrmViewNew.ListSubVar6;
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }

                            GrdDespatch.Rows[RowCount - 1].Cells["Rate"].Value = SW.SWGet_NameTwo("Rate", "Tbl_SCPoOp", "ItemCode", FrmView.listvar, "PONO", TxtSCPoNo.Text);

                            //}
                            //else
                            //{
                            //    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            //}

                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdDespatch, FrmViewNew.listvar, FrmViewNew.ListSubVar4, FrmViewNew.ListSubVar5, 1, 35, 36))
                            {
                                GrdDespatch.CurrentRow.Cells["ItemCode"].Value = FrmViewNew.listvar;
                                GrdDespatch.CurrentRow.Cells["ItemName"].Value = FrmViewNew.ListSubVar;
                                GrdDespatch.CurrentRow.Cells["CustPartNo"].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.CurrentRow.Cells["Uom"].Value = FrmViewNew.ListSubVar1;
                                GrdDespatch.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.CurrentRow.Cells["Length"].Value = FrmViewNew.ListSubVar2;
                                GrdDespatch.CurrentRow.Cells["Width1"].Value = FrmViewNew.ListSubVar3;
                                GrdDespatch.CurrentRow.Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.CurrentRow.Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);

                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmViewNew.listvar, Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Density"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["Length"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["Width1"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["ThickNess"].Value), out Weight);
                                GrdDespatch.CurrentRow.Cells["Weight"].Value = Weight;
                                GrdDespatch.CurrentRow.Cells["Qty"].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["Qty"];
                                GrdDespatch.CurrentRow.Cells["LayoutNo"].Value = "";

                                GrdDespatch.CurrentRow.Cells["MGrnNo"].Value = FrmViewNew.ListSubVar4;
                                GrdDespatch.CurrentRow.Cells["MGrnItem"].Value = FrmViewNew.ListSubVar5;
                                GrdDespatch.CurrentRow.Cells["Qty"].Value = FrmViewNew.ListSubVar6;
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }

                            GrdDespatch.CurrentRow.Cells["Rate"].Value = SW.SWGet_NameTwo("Rate", "Tbl_SCPoOp", "ItemCode", FrmView.listvar, "PONO", TxtSCPoNo.Text);

                            //}
                            //else
                            //{
                            //    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            //}

                        }
                        break;


                    case "Laser":
                             RowCount = GrdDespatch.RowCount;
                        if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdDespatch, FrmViewNew.listvar, FrmViewNew.ListSubVar4, FrmViewNew.ListSubVar5, 1, 35, 36))
                            {
                                RowCount = GrdDespatch.RowCount;
                                GrdDespatch.Rows.Add();
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmViewNew.listvar;
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = FrmViewNew.ListSubVar;
                                GrdDespatch.Rows[RowCount - 1].Cells["CustPartNo"].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdDespatch.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells["Length"].Value = FrmViewNew.ListSubVar4;
                                GrdDespatch.Rows[RowCount - 1].Cells["Width1"].Value = FrmViewNew.ListSubVar5;
                                GrdDespatch.Rows[RowCount - 1].Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmViewNew.listvar, Convert.ToDouble(GrdDespatch.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdDespatch.Rows[RowCount - 1].Cells["Weight"].Value = Weight;
                                GrdDespatch.Rows[RowCount - 1].Cells["Qty"].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells["Qty"];
                                GrdDespatch.Rows[RowCount - 1].Cells["LayoutNo"].Value = FrmViewNew.ListSubVar1;

                                //GrdDespatch.Rows[RowCount - 1].Cells["MGrnNo"].Value = FrmViewNew.ListSubVar4;
                                //GrdDespatch.Rows[RowCount - 1].Cells["MGrnItem"].Value = FrmViewNew.ListSubVar5;
                                GrdDespatch.Rows[RowCount - 1].Cells["Qty"].Value = FrmViewNew.ListSubVar6;
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }

                            GrdDespatch.Rows[RowCount - 1].Cells["Rate"].Value = SW.SWGet_NameTwo("Rate", "Tbl_SCPoOp", "ItemCode", FrmView.listvar, "PONO", TxtSCPoNo.Text);

                            //}
                            //else
                            //{
                            //    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            //}

                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdDespatch, FrmViewNew.listvar, FrmViewNew.ListSubVar4, FrmViewNew.ListSubVar5, 1, 35, 36))
                            {
                                GrdDespatch.CurrentRow.Cells["ItemCode"].Value = FrmViewNew.listvar;
                                GrdDespatch.CurrentRow.Cells["ItemName"].Value = FrmViewNew.ListSubVar;
                                GrdDespatch.CurrentRow.Cells["CustPartNo"].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.CurrentRow.Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdDespatch.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.CurrentRow.Cells["Length"].Value = FrmViewNew.ListSubVar4;
                                GrdDespatch.CurrentRow.Cells["Width1"].Value = FrmViewNew.ListSubVar5;
                                GrdDespatch.CurrentRow.Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdDespatch.CurrentRow.Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);

                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmViewNew.listvar, Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Density"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["Length"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["Width1"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["ThickNess"].Value), out Weight);
                                GrdDespatch.CurrentRow.Cells["Weight"].Value = Weight;
                                GrdDespatch.CurrentRow.Cells["Qty"].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["Qty"];
                                GrdDespatch.CurrentRow.Cells["LayoutNo"].Value = FrmViewNew.ListSubVar1;

                               // GrdDespatch.CurrentRow.Cells["MGrnNo"].Value = FrmViewNew.ListSubVar4;
                                //GrdDespatch.CurrentRow.Cells["MGrnItem"].Value = FrmViewNew.ListSubVar5;
                                GrdDespatch.CurrentRow.Cells["Qty"].Value = FrmViewNew.ListSubVar6;
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }

                            GrdDespatch.CurrentRow.Cells["Rate"].Value = SW.SWGet_NameTwo("Rate", "Tbl_SCPoOp", "ItemCode", FrmView.listvar, "PONO", TxtSCPoNo.Text);

                            //}
                            //else
                            //{
                            //    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            //}

                        }
                        break;



                    case "InnerItem":
                        int RowCount1 = GrdIssueItem.RowCount;
                        int CurrentRow = GrdIssueItem.CurrentRow.Index;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerUom"].Value = FrmViewNew.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                //GrdIssueItem.Rows[RowCount - 1].Cells["InnerType"].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["PONO"].Value = FrmViewNew.ListSubVar3;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"];

                                if (Convert.ToString(GrdIssueItem.Rows[CurrentRow].Cells["InnerType"].Value) == "Scrap")
                                {
                                    String LayoutNo = (Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value));
                                    String Scrap = SW.SWGet_NameTwo("ScrapWeightKg", "viwScLaser", "SheetIndexName", TxtShearingItemCode.Text, "ENTRYNO", LayoutNo);
                                    

                                    if (Convert.ToDouble(Scrap)>0)
                                    {
                                        GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Value = SW.SWGet_NameTwo("TotalScrap", "viwScLaser", "SheetIndexName", TxtShearingItemCode.Text, "ENTRYNO", LayoutNo);
                                        GrdIssueItem.Rows[RowCount - 1].Cells["InnerWeight"].Value = SW.SWGet_NameTwo("TotalScrap", "viwScLaser", "SheetIndexName", TxtShearingItemCode.Text, "ENTRYNO", LayoutNo);
                                    }

                                }
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.CurrentRow.Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells["InnerUom"].Value = FrmViewNew.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                                // GrdIssueItem.CurrentRow.Cells["InnerType"].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["PONO"].Value = FrmViewNew.ListSubVar3;
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells["InnerQty"];

                           
                               if (Convert.ToString(GrdIssueItem.Rows[CurrentRow].Cells["InnerType"].Value) == "Scrap")
                               {
                                    String LayoutNo = (Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value));
                                    String Scrap = SW.SWGet_NameTwo("ScrapWeightKg", "viwScLaser", "SheetIndexName", TxtShearingItemCode.Text, "ENTRYNO", LayoutNo);


                                    if (Convert.ToDouble(Scrap) > 0)
                                    {
                                        GrdIssueItem.Rows[CurrentRow].Cells["InnerQty"].Value = SW.SWGet_NameTwo("TotalScrap", "viwScLaser", "SheetIndexName", TxtShearingItemCode.Text, "ENTRYNO", LayoutNo);
                                        GrdIssueItem.Rows[CurrentRow].Cells["InnerWeight"].Value = SW.SWGet_NameTwo("TotalScrap", "viwScLaser", "SheetIndexName", TxtShearingItemCode.Text, "ENTRYNO", LayoutNo);

                                       
                                    }

                                }
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                    case "InnerItemFG":
                        int RowCount2 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount2)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerUom"].Value = FrmViewNew.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                                // GrdIssueItem.Rows[RowCount - 1].Cells["InnerType"].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmViewNew.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmViewNew.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.listvar);
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value = FrmViewNew.listvar;
                                GrdIssueItem.CurrentRow.Cells["InnerItemName"].Value = FrmViewNew.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells["InnerUom"].Value = FrmViewNew.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                                // GrdIssueItem.CurrentRow.Cells["InnerType"].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String DesMemoNo)
        {
            try
            {
                DataSet DS = new DataSet();
                string po = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                DS = BL.SelectSCDcDS(DesMemoNo, "SelectHD", "", "", "", "", "", "", Dtcheck);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    string[] no = po.Split('/');

                    ChkRework.Enabled = false;
                    CmbDcType.Enabled = false;

                    TxtDesMemoNo.Text = no[0].Substring(no[0].Length - 9, 9);
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();

                    if (Convert.ToString(DS.Tables[0].Rows[0]["Reworks"]) == "1")
                    {
                        ChkRework.Checked = true;
                    }
                    else
                    {
                        ChkRework.Checked = false;
                    }

                    if (Convert.ToString(DS.Tables[0].Rows[0]["DesMemoDate"]) == "")
                    {
                        TxtDesMemoDate.Text = "";
                    }
                    else
                    {
                        TxtDesMemoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["DesMemoDate"]).ToString("dd/MM/yyyy"));

                    }
                    //string aa = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedVendor"]).ToString();
                    //string bb = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedtrue"]).ToString();
                    //string cc = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedfalse"]).ToString();
                    //if (aa == bb)
                    //{
                    //    DataTable DtVendor = BL.GetUnApprovedVendor(DS.Tables[0].Rows[0]["SubContCode"].ToString());
                    //    if (DtVendor.Rows.Count > 0)
                    //    {
                    //        TxtSubConCode.Text = DtVendor.Rows[0]["VendorCode"].ToString();
                    //        TxtSubConName.Text = DtVendor.Rows[0]["VendorName"].ToString();
                    //    }
                    //    else
                    //    {
                    //        TxtSubConCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                    //        TxtSubConName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                    //    }
                    //}
                    //else if (aa == cc)
                    //{
                    //TxtSubConCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                    //TxtSubConName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                    //}


                    if (MdlAuto.UNAPPROVEDVENDOR == "1")
                    {
                        DataTable DtVendor = BL.GetUnApprovedVendor(DS.Tables[0].Rows[0]["SubContCode"].ToString());
                        if (DtVendor.Rows.Count > 0)
                        {
                            TxtSubConCode.Text = DtVendor.Rows[0]["VendorCode"].ToString();
                            TxtSubConName.Text = DtVendor.Rows[0]["VendorName"].ToString();
                        }
                        else
                        {
                            TxtSubConCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                            TxtSubConName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                        }
                    }
                    else
                    {
                        TxtSubConCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                        TxtSubConName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                    }
                    txtSchNo.Text = DS.Tables[0].Rows[0]["ScheduleNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ScheduleDate"]) == "")
                    {
                        TxtSchDate.Text = "";
                    }
                    else
                    {
                        TxtSchDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSCPoNo.Text = DS.Tables[0].Rows[0]["SubContPoNo"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    CmbDcType.Text = DS.Tables[0].Rows[0]["DCType"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["SubContPoDate"]) == "")
                    {
                        TxtSCPoDate.Text = "";
                    }
                    else
                    {
                        TxtSCPoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["SubContPoDate"]).ToString("dd/MM/yyyy"));
                    }
                    //if (DS.Tables[0].Rows[0]["Reworks"].ToString() == "0")
                    //{
                    //    ChkRework.Checked = true;
                    //}
                    //else
                    //{
                    //    ChkRework.Checked = false;
                    //}
                    txtAmount.Text = DS.Tables[0].Rows[0]["AmountInWords"].ToString();
                    TxtVehicleNo.Text = DS.Tables[0].Rows[0]["VehicleNo"].ToString();
                    TxtSubTotal.Text = DS.Tables[0].Rows[0]["Subtotal"].ToString();
                    TxtTaxTotal.Text = DS.Tables[0].Rows[0]["Tax"].ToString();
                    TxtNetamt.Text = DS.Tables[0].Rows[0]["NetAmount"].ToString();
                    CmpStockType.Text = DS.Tables[0].Rows[0]["StockType"].ToString();
                    TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    txttimenow.Text = DS.Tables[0].Rows[0]["Timenow"].ToString();
                    TxtCustomerName.Text = SW.SWGetTblFld("CustomerName", "Tbl_Customerht", "CustomerCode", TxtCustomerCode.Text, "", "", "", "");
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DueDate"]) == "")
                    {
                        TxtDute.Text = "";
                    }
                    else
                    {
                        TxtDute.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                    } 
                    TxtPlaceofdespatch.Text = DS.Tables[0].Rows[0]["Placeofdespatch"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable1(String DesMemoNo)
        {
            try
            {
                DataSet DS = new DataSet();
                //string po = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                DS = BL.SelectSCDcDS(DesMemoNo, "SelectHD", "", "", "", "", "", "", Dtcheck);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    //  string[] no = po.Split('/');

                    ChkRework.Enabled = false;
                    CmbDcType.Enabled = false;

                    // TxtDesMemoNo.Text = no[0].Substring(no[0].Length - 8, 8);
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();

                    if (Convert.ToString(DS.Tables[0].Rows[0]["Reworks"]) == "1")
                    {
                        ChkRework.Checked = true;
                    }
                    else
                    {
                        ChkRework.Checked = false;
                    }

                    if (Convert.ToString(DS.Tables[0].Rows[0]["DesMemoDate"]) == "")
                    {
                        TxtDesMemoDate.Text = "";
                    }
                    else
                    {
                        TxtDesMemoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["DesMemoDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSubConCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                    TxtSubConName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                    txtSchNo.Text = DS.Tables[0].Rows[0]["ScheduleNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ScheduleDate"]) == "")
                    {
                        TxtSchDate.Text = "";
                    }
                    else
                    {
                        TxtSchDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSCPoNo.Text = DS.Tables[0].Rows[0]["SubContPoNo"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    CmbDcType.Text = DS.Tables[0].Rows[0]["DCType"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["SubContPoDate"]) == "")
                    {
                        TxtSCPoDate.Text = "";
                    }
                    else
                    {
                        TxtSCPoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["SubContPoDate"]).ToString("dd/MM/yyyy"));
                    }
                    //if (DS.Tables[0].Rows[0]["Reworks"].ToString() == "0")
                    //{
                    //    ChkRework.Checked = true;
                    //}
                    //else
                    //{
                    //    ChkRework.Checked = false;
                    //}
                    CmpStockType.Text = DS.Tables[0].Rows[0]["StockType"].ToString();
                    TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustomerName.Text = SW.SWGetTblFld("CustomerName", "Tbl_Customerht", "CustomerCode", TxtCustomerCode.Text, "", "", "", "");
                    txtAmount.Text = DS.Tables[0].Rows[0]["AmountInWords"].ToString();
                    TxtVehicleNo.Text = DS.Tables[0].Rows[0]["VehicleNo"].ToString();
                    TxtPlaceofdespatch.Text = DS.Tables[0].Rows[0]["Placeofdespatch"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String DesMemoNo)
        {
            try
            {
                string Sh = "";
                DataSet DS = new DataSet();
                DS = BL.SelectSCDcDS(DesMemoNo, "SelectDt", "", "", "", "", "", "", Dtcheck);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdDespatch.Rows.Add();
                        GrdDespatch.Rows[i].Cells["JobcardNo"].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdDespatch.Rows[i].Cells["ItemCode"].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdDespatch.Rows[i].Cells["ItemName"].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        string sp = (DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        string[] sps;
                        sps = sp.Split("-".ToCharArray());
                        Sh = sps[0] + '-' + sps[1] + '-' + sps[2];
                        GrdDespatch.Rows[i].Cells["CustPartNo"].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Sh, "", "", "", "");
                        //GrdDespatch.Rows[i].Cells["CustPartNo"].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdDespatch.Rows[i].Cells["Qty"].Value = DS.Tables[0].Rows[i]["POQuantity"].ToString();
                        GrdDespatch.Rows[i].Cells["Uom"].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdDespatch.Rows[i].Cells["PurchaseUom"].Value = DS.Tables[0].Rows[i]["PurchaseUom"].ToString();
                        GrdDespatch.Rows[i].Cells["ConvertQty"].Value = DS.Tables[0].Rows[i]["ConversionQty"].ToString();
                        GrdDespatch.Rows[i].Cells["RetItemCode"].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdDespatch.Rows[i].Cells["RetitemName"].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString(), "", "", "", "");
                        GrdDespatch.Rows[i].Cells["RetQty"].Value = DS.Tables[0].Rows[i]["RetQuantity"].ToString();
                        GrdDespatch.Rows[i].Cells["Length"].Value = DS.Tables[0].Rows[i]["ItemLength"].ToString();
                        GrdDespatch.Rows[i].Cells["Width1"].Value = DS.Tables[0].Rows[i]["ItemWidth"].ToString();
                        GrdDespatch.Rows[i].Cells["ThickNess"].Value = DS.Tables[0].Rows[i]["ItemThickness"].ToString();
                        GrdDespatch.Rows[i].Cells["Density"].Value = DS.Tables[0].Rows[i]["Density"].ToString();
                        GrdDespatch.Rows[i].Cells["Weight"].Value = DS.Tables[0].Rows[i]["Weight"].ToString();
                        GrdDespatch.Rows[i].Cells["LayoutNo"].Value = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                        GrdDespatch.Rows[i].Cells["Rate"].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdDespatch.Rows[i].Cells["Remarks"].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdDespatch.Rows[i].Cells["GRNNO"].Value = DS.Tables[0].Rows[i]["GRNNO"].ToString();

                        GrdDespatch.Rows[i].Cells["Amount"].Value = DS.Tables[0].Rows[i]["Amount"].ToString();
                        GrdDespatch.Rows[i].Cells["Tax"].Value = DS.Tables[0].Rows[i]["Tax"].ToString();
                        GrdDespatch.Rows[i].Cells["CGST"].Value = DS.Tables[0].Rows[i]["CGST"].ToString();
                        GrdDespatch.Rows[i].Cells["CGSTAmount"].Value = DS.Tables[0].Rows[i]["CGSTAmount"].ToString();
                        GrdDespatch.Rows[i].Cells["SGST"].Value = DS.Tables[0].Rows[i]["SGST"].ToString();
                        GrdDespatch.Rows[i].Cells["SGSTAmount"].Value = DS.Tables[0].Rows[i]["SGSTAmount"].ToString();
                        GrdDespatch.Rows[i].Cells["IGST"].Value = DS.Tables[0].Rows[i]["IGST"].ToString();
                        GrdDespatch.Rows[i].Cells["IGSTAmount"].Value = DS.Tables[0].Rows[i]["IGSTAmount"].ToString();
                        GrdDespatch.Rows[i].Cells["UTGST"].Value = DS.Tables[0].Rows[i]["UTGST"].ToString();
                        GrdDespatch.Rows[i].Cells["UTGSTAmount"].Value = DS.Tables[0].Rows[i]["UTGSTAmount"].ToString();

                        GrdDespatch.Rows[i].Cells["BomRevision"].Value = DS.Tables[0].Rows[i]["BomRevision"].ToString();
                        GrdDespatch.Rows[i].Cells["ProcessRevision"].Value = DS.Tables[0].Rows[i]["ProcessRevision"].ToString();
                        GrdDespatch.Rows[i].Cells["DueDate"].Value = DS.Tables[0].Rows[i]["DueDate"].ToString();

                        GrdDespatch.Rows[i].Cells["MGrnNo"].Value = DS.Tables[0].Rows[i]["MGrnNo"].ToString();
                        GrdDespatch.Rows[i].Cells["MGrnItem"].Value = DS.Tables[0].Rows[i]["MGrnItemcode"].ToString();
                        GrdDespatch.Rows[i].Cells["OperationPartNo"].Value = DS.Tables[0].Rows[i]["OperationPartNo"].ToString();
                        
                    }
                    if (TxtLocationCode.Text != "")
                    {
                        MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (TxtSubConCode.Text != "")
                    {
                        MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", TxtSubConCode.Text);
                    }

                    SubTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayIssueTable(String DesMemoNo, String Type)
        {
            try
            {
                try
                {
                    DtData1 = BL.SelectSCDc(DesMemoNo, Type, "", "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayOperationTable(String DesMemoNo, String Type)
        {
            try
            {
                try
                {
                    DtData2 = BL.SelectSCDc(DesMemoNo, Type, "", "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayTrayTable(String DesMemoNo, String Type)
        {
            try
            {
                try
                {
                    DtData7 = BL.SelectSCDc(DesMemoNo, Type, "", "", "", "", "", "", Dtcheck, DtPOcheck, DtData7);
                    if (DtData7.Rows.Count > 0)
                    {
                        //ChkTray.Checked = true;
                        LinkTray.Visible = true;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayMGRNNOTable(String DesMemoNo, String Type)
        {
            try
            {
                try
                {

                    GrdMGrnno.Clear();
                    DtData3 = BL.SelectSCDc(DesMemoNo, "SelectMGrnno", "", "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);

                    int row = DtData3.Rows.Count;

                    if (row > 0)
                    {
                        GrdMGrnno.Rows.Fixed = 1;
                        GrdMGrnno.DataSource = DtData3;
                        SW.SWRowHeaderNoComp(GrdMGrnno);

                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDesMemoDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDesMemoDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDesMemoDate);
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

        private void TxtDesMemoDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDesMemoDate.Text != "")
                {
                    if (TxtDesMemoDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDesMemoDate.Text);
                        TxtDesMemoDate.Clear();
                        TxtDesMemoDate.Focus();
                    }
                }
                if (SW.SWValidateDate(Convert.ToDateTime(TxtDesMemoDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    MessageBox.Show("DC Date Should be Within the Accounting Year");
                    TxtDesMemoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtPlaceofdespatch.Text != "")
               {
                   if (BtnSubmit.Text == "&Submit")
                   {

                       Callsearch("SubContractor");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                       FrmV.Show(this);


                   }
                   
              }
             else
             {
                MessageBox.Show("Place Of Despatch Should Not Be Empty", SW.strCompanyName);
                return;
            }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(LblS3, LblHelp1, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;

                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("SubContractor");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("SubContractor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchNo_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Sch");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSchNo_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        SW.VisibleF1Hlp(TxtSchNo, LblHelp1, 0);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            //    {
            //        int ascii = Convert.ToInt16(e.KeyCode);
            //        if (ascii == 8 || ascii == 46)
            //        {
            //            TxtSchNo.Clear();
            //            TxtSchDate.Clear();
            //            TxtSCPoNo.Clear();
            //            TxtSCPoDate.Clear();
            //            GrdIssue.Rows.Clear();
            //            GrdOperation.Rows.Clear();
            //            GrdDespatch.Rows.Clear();
            //            return;
            //        }
            //        else
            //        {
            //            int keyCode = (int)Keys.F1;
            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("Sch");
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            //                FrmV.Show(this);
            //            }
            //            else
            //            {
            //                e.SuppressKeyPress = false;
            //                e.Handled = true;
            //            }
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        int ascii = Convert.ToInt16(e.KeyChar);
            //        if (ascii == 8 || ascii == 46)
            //        {
            //            TxtSchNo.Clear();
            //            TxtSchDate.Clear();
            //            TxtSCPoNo.Clear();
            //            TxtSCPoDate.Clear();
            //            GrdIssue.Rows.Clear();
            //            GrdOperation.Rows.Clear();
            //            GrdDespatch.Rows.Clear();
            //            return;
            //        }
            //        else
            //        {
            //            Callsearch("Sch");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            //            FrmV.Show(this);
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSchNo_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp1.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSchDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSchDate, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSchDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSchDate.Text != "")
                {
                    if (TxtSchDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSchDate.Text);
                        TxtSchDate.Clear();
                        TxtSchDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSchDate.Text), "Despatch Memo Date") == false)
                        {
                            TxtSchDate.Text = "";
                            TxtSchDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtVehicleNo.Text == "")
                {
                    //if (txtSchNo.Text != "")
                    //{
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("SCPo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Schedule Should Not be Empty");
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCPoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtVehicleNo.Text == "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        //  SW.VisibleF1Hlp(LblS5, LblHelp1, 0);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtVehicleNo.Text == "")
                {
                    //if (txtSchNo.Text != "")
                    //{
                        if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                        {
                            int keyCode = (int)Keys.F1;

                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("SCPo");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }
                        }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Schedule Should Not be Empty");
                    //}
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (txtSchNo.Text != "")
                    //{
                        if (TxtVehicleNo.Text == "")
                        {
                            Callsearch("SCPo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Schedule Should Not be Empty");
                    //}
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCPoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCPoDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS6, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCPoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSCPoDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSCPoDate.Text != "")
                {
                    if (TxtSCPoDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSCPoDate.Text);
                        TxtSCPoDate.Clear();
                        TxtSCPoDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("SubContractor PO Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSCPoDate.Text), "Despatch Memo Date") == false)
                        {
                            TxtSCPoDate.Text = "";
                            TxtSCPoDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDesMemoDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSCPoDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }
            }
            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
            }
        }

        private void GrdDespatch_CellContentClick(object sender, DataGridViewCellEventArgs e)
        
  {
            try
            {
                
                if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 10)
                    {
                        MainVisibleStatus("Disable");
                        TxtIssJobCardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["JobcardNo"].Value);
                        TxtIssPartCode.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                        TxtIssPartName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemName"].Value);
                        txtDcQty.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["Qty"].Value);
                        GrdIssue.Focus();

                        string ItemType = SW.SWGet_Name("ItemType", "Tbl_JobCard", "JobCardNo", Convert.ToString(TxtIssJobCardNo.Text));

                        if (DtData1.Rows.Count >= 1)
                        {
                            FillInnerGridIssue(DtData1, "DtData1");
                        }


                        //if (ChkInnerData(DtData1, "DtData1", TxtIssPartCode.Text, TxtIssJobCardNo.Text) == true)
                        //{
                        //    FillInnerGridIssue(DtData1, "DtData1");
                        //}
                        else
                        {

                            if (ItemType == "Material" && CmbDcType.Text == "")
                            {
                                DataSet DS = new DataSet();
                                GrdIssue.Rows.Clear();
                                DS = BL.SelectSCDcDS("", "JCItemPending", TxtLocationCode.Text, "", TxtIssJobCardNo.Text, "", "", "", Dtcheck);
                                int row = DS.Tables[0].Rows.Count;
                                if (row > 0)
                                {
                                    for (int i = 0; i < row; i++)
                                    {
                                        GrdIssue.Rows.Add();
                                        GrdIssue.Rows[i].Cells[0].Value = "Material";
                                        GrdIssue.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                                        GrdIssue.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                                        GrdIssue.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Norms"].ToString();
                                        GrdIssue.Rows[i].Cells[4].Value = "";
                                        GrdIssue.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["PendingQty"].ToString();
                                        GrdIssue.Rows[i].Cells[5].ReadOnly = true;
                                        GrdIssue.Rows[i].Cells[6].Value = "0";
                                        GrdIssue.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                                    }
                                }


                                DataTable Dt2 = BL.SelectSCDc(TxtSubConCode.Text, "DCPedningDetails", TxtLocationCode.Text, TxtIssPartCode.Text, TxtIssJobCardNo.Text, "", "", "", Dtcheck, DtPOcheck, DtData2);
                                if (Dt2.Rows.Count > 0)
                                {
                                    PopUp PP = new PopUp();
                                    PP.Data(Dt2, this, "Subcontractor DC", null);
                                    PP.Text = "Previous JobCard Pending Details";
                                    PP.ShowDialog();
                                }

                            }
                        }


                        //GrpBoxIss.Left = (this.Width / 2) - (GrpBoxIss.Width / 2);
                        //GrpBoxIss.Top = (this.Height / 3) - (GrpBoxIss.Height / 3);


                        MainVisibleStatus("Disable");
                        GrpBoxIss.Visible = true;
                        GrpBoxIss.BringToFront();
                        GrpBoxOp.Visible = false;
                        LblDelRow.Visible = false;


                    }

                    else if (GrdDespatch.CurrentCell.ColumnIndex == 11)
                    {

                        if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
                        {
                            MainVisibleStatus("Disable");
                            TxtOpJobCardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["JobcardNo"].Value);
                            TxtOpPartNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                            TxtOpPartName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemName"].Value);

                            int row = GrdDespatch.CurrentRow.Index + 1;
                            GrpBoxOp.Left = (this.Width / 2) - (GrpBoxOp.Width / 2);
                            GrpBoxOp.Top = (this.Height / 3) - (GrpBoxOp.Height / 3);
                            if (DtData1.Rows.Count >= 1)
                            {
                                int j = 0;
                                j = DtData1.Rows.Count;
                                if ((j > 0))
                                {
                                    while ((j > 0))
                                    {
                                        if ((DtData1.Rows[j - 1]["JobCardNo"].ToString() == TxtOpJobCardNo.Text &&
                                            DtData1.Rows[j - 1]["ItemCode"].ToString() == TxtOpPartNo.Text &&
                                            DtData1.Rows[j - 1]["RowNo"].ToString() == row.ToString()))
                                        {

                                            FillInnerGridOp(DtData2, "DtData2", DtData1.Rows[j - 1]["Groupcode"].ToString(), DtData1.Rows[j - 1]["IssueItemcode"].ToString());
                                            j -= DtData1.Rows.Count;
                                        }
                                        j -= 1;
                                    }
                                }

                            }
                            MainVisibleStatus("Disable");
                            GrpBoxOp.Visible = true;
                            GrpBoxOp.BringToFront();
                        }



                    }
                    else if (GrdDespatch.CurrentCell.ColumnIndex == 38)
                    {

                        if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
                        {
                            MainVisibleStatus("Disable");
                            TxtJobcardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["JobcardNo"].Value);
                            TxPartNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                            TxtReturnItem.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["RetItemCode"].Value);

                            int row = GrdDespatch.CurrentRow.Index + 1;
                            TrayDetails.Left = (this.Width / 2) - (TrayDetails.Width / 2);
                            TrayDetails.Top = (this.Height / 3) - (TrayDetails.Height / 3);
                            if (DtData7.Rows.Count >= 1)
                            {
                                int j = 0;
                                j = DtData7.Rows.Count;
                                if ((j > 0))
                                {
                                    while ((j > 0))
                                    {
                                        if ((DtData7.Rows[j - 1]["JobCardNo"].ToString() == TxtJobcardNo.Text &&
                                            DtData7.Rows[j - 1]["ItemCode"].ToString() == TxPartNo.Text &&
                                            DtData7.Rows[j - 1]["RowNo"].ToString() == row.ToString()))
                                        {

                                            FillInnerGridTray(DtData7, "DtData7");
                                            j -= DtData7.Rows.Count;
                                        }
                                        j -= 1;
                                    }
                                }

                            }
                            MainVisibleStatus("Disable");
                            TrayDetails.Visible = true;
                            TrayDetails.BringToFront();
                        }



                    }
                    if (GrdDespatch.CurrentCell.ColumnIndex == 9)
                    {
                        if (Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value) != "")
                        {
                            if (CmbDcType.Text == "Laser")
                            {
                                double Qty = 0;
                                double.TryParse( SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode",Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value)),out Qty);
                        
                              

                                //if (Qty >= Convert.ToDouble(GrdDespatch.CurrentRow.Cells[4].Value))
                                //{
                                    GrpBox1.Visible = false;
                                    GrpBox2.Visible = false;
                                    GrpBox3.Visible = false;
                                    GrbShearing.Visible = true;
                                    GrpBox1.Visible = false;
                                    GrdDespatch.Visible = false;
                                    GrpBox3.Visible = false;
                                    GrpBoxIss.Visible = false;
                                    GrpBoxOp.Visible = false;
                                    GrbShearing.BringToFront();
                                    GrbShearing.Focus();

                                    //txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[2].Value);
                                    TxtShearingItemName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemName"].Value);
                                    TxtShearingItemCode.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                                    TxtLayOutNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["LayoutNo"].Value);
                                    if (Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["Weight"].Value) != "")
                                    {
                                        s = Math.Round(Convert.ToDouble((GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["Weight"].Value)), 2);
                                    }
                                    else
                                    {
                                        s = 0.00;
                                    }

                                    double Qty1 = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                                    //TxtshearWeight.Text = Convert.ToString(s);

                                    double S1 = (s * Qty1);
                                    TxtshearWeight.Text = Convert.ToString(S1);

                                    txtLength.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["Length"].Value));
                                    TxtWidth.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["Width1"].Value));
                                    TxtThickness.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["ThickNess"].Value));
                                    //TxtMGrnNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["MGrnNo"].Value);
                                    //TxtMGrnitem.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["MGrnItem"].Value);

                                    TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                                    txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                                    txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                                    txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);
                                    //string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells[0].Value);

                                    String RecQty = Convert.ToString(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                                    //String PndQty = Convert.ToString(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                                    double Norms = 0.0000;

                                    GrdIssueItem.Rows.Clear();
                                    TxtComPonent.Clear();
                                    TxtTotalWeightShearing.Text = "0.00";
                                    TxtCutBit.Clear();
                                    Txtscrap.Clear();
                                    Txtscrapper.Clear();
                                    InnerDataCheck(DtData6, "DtData6");
                                    if (DtData6.Rows.Count >= 1 && Flag == false)
                                    {
                                        FillInnerGrid5(DtData6, "DtData6");
                                        Flag = true;
                                        WeightTotal();
                                    }
                                    InnerDataCheck(DtData5, "DtData1");
                                    if (DtData5.Rows.Count >= 1 && Flag == false)
                                    {
                                        FillInnerGrid5(DtData5, "DtData5");
                                        Flag = true;
                                        WeightTotal();
                                        return;
                                    }

                                    if ((BtnSubmit.Text == "&Submit") && (SW.strCompanyName == "CKB"))
                                    {
                                        FillNestlingItem();
                                    }

                                    DataSet DS = new DataSet();

                                   // DS = BL.SelectSCDcDS( "","Laser",Convert.ToString(GrdDespatch.CurrentRow.Cells[4].Value),"","","","","", Dtcheck);
                                    DS = BL.SelectSCDcDS("", "Laser", Convert.ToString(GrdDespatch.CurrentRow.Cells[8].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells[17].Value), TxtSCPoNo.Text, Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value), "", "", Dtcheck);

                                    if (DS.Tables[0].Rows.Count > 0)
                                    {
                                        int intr = 0;

                                        for (int inti = 0; inti < DS.Tables[0].Rows.Count; inti++)
                                        {
                                            GrdIssueItem.Rows.Add();

                                            GrdIssueItem.Rows[intr].Cells[0].Value = "Component";
                                            GrdIssueItem.Rows[intr].Cells[1].Value = DS.Tables[0].Rows[inti]["ItemCode"];
                                            GrdIssueItem.Rows[intr].Cells[2].Value = DS.Tables[0].Rows[inti]["ItemName"];
                                            GrdIssueItem.Rows[intr].Cells[3].Value = DS.Tables[0].Rows[inti]["UOM"];
                                            GrdIssueItem.Rows[intr].Cells[4].Value = DS.Tables[0].Rows[inti]["ProducedQty"];
                                            GrdIssueItem.Rows[intr].Cells[5].Value = DS.Tables[0].Rows[inti]["Length"];
                                            GrdIssueItem.Rows[intr].Cells[6].Value = DS.Tables[0].Rows[inti]["Width"];
                                            GrdIssueItem.Rows[intr].Cells[7].Value = DS.Tables[0].Rows[inti]["ThickNess"];
                                           // GrdIssueItem.Rows[intr].Cells[8].Value = SW.SWGet_NameTwo("ProducedWeightKg", "viwScLaser", "SheetIndexName", TxtShearingItemCode.Text, "ChildPartBlank", Convert.ToString(DS.Tables[0].Rows[inti]["ItemCode"]));
                                            GrdIssueItem.Rows[intr].Cells[8].Value = DS.Tables[0].Rows[inti]["ProducedWeightKg"];
                                            GrdIssueItem.Rows[intr].Cells[9].Value = DS.Tables[0].Rows[inti]["PONo"];
                                            intr++;
                                        }
                                    }

                                


                                }
                                //else
                                //{

                                //    return;

                                //}

                            //}
                            else
                            {
                                GrpBox1.Visible = false;
                                GrpBox2.Visible = false;
                                GrpBox3.Visible = false;
                                GrbShearing.Visible = true;
                                GrpBox1.Visible = false;
                                GrdDespatch.Visible = false;
                                GrpBox3.Visible = false;
                                GrpBoxIss.Visible = false;
                                GrpBoxOp.Visible = false;
                                GrbShearing.BringToFront();
                                GrbShearing.Focus();

                                //txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[2].Value);
                                TxtShearingItemName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemName"].Value);
                                TxtShearingItemCode.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                                TxtLayOutNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["LayoutNo"].Value);
                                if (Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["Weight"].Value) != "")
                                {
                                    s = Math.Round(Convert.ToDouble((GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["Weight"].Value)), 2);
                                }
                                else
                                {
                                    s = 0.00;
                                }
                                TxtshearWeight.Text = Convert.ToString(s);
                                txtLength.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["Length"].Value));
                                TxtWidth.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["Width1"].Value));
                                TxtThickness.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["ThickNess"].Value));
                                TxtMGrnNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["MGrnNo"].Value);
                                TxtMGrnitem.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["MGrnItem"].Value);

                                TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                                txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                                txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                                txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);
                                //string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells[0].Value);

                                String RecQty = Convert.ToString(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                                //String PndQty = Convert.ToString(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                                double Norms = 0.0000;

                                GrdIssueItem.Rows.Clear();
                                TxtComPonent.Clear();
                                TxtTotalWeightShearing.Text = "0.00";
                                TxtCutBit.Clear();
                                Txtscrap.Clear();
                                Txtscrapper.Clear();
                                InnerDataCheck(DtData6, "DtData6");
                                if (DtData6.Rows.Count >= 1 && Flag == false)
                                {
                                    FillInnerGrid5(DtData6, "DtData6");
                                    Flag = true;
                                    WeightTotal();
                                }
                                InnerDataCheck(DtData5, "DtData1");
                                if (DtData5.Rows.Count >= 1 && Flag == false)
                                {
                                    FillInnerGrid5(DtData5, "DtData5");
                                    Flag = true;
                                    WeightTotal();
                                    return;
                                }

                                if ((BtnSubmit.Text == "&Submit") && (SW.strCompanyName == "CKB"))
                                {
                                    FillNestlingItem();
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please enter the Layout No", SW.strCompanyName);
                            return;
                        }


                    }


                    //else if (GrdDespatch.CurrentCell.ColumnIndex == 22)
                    //{

                    //    groupBox4.Visible = true;
                    //    BringToFront();
                    //}
                }


            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                {

                    if (TxtSCPoNo.Text != "")
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
                    }

                    else if (CmbDcType.Text == "Project SC Rework Item")
                    {
                        if (TxtSCPoNo.Text != "")
                        {
                            Callsearch("ToolFlowProcess");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                    }

                    else
                    {
                        if (CmbDcType.Text == "General")
                        {
                            if (TxtSCPoNo.Text == "")
                            {
                                MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                                return;
                            }
                        }

                    }

                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                {
                    //if (TxtSCPoNo.Text != "")
                    //{
                    if (CmbDcType.Text == "Laser")
                    {

                        Callsearch("Laser");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);


                    }
                    else
                    {
                        Callsearch("Sheet");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
                    }
                    //}


                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 12)
                {
                    //if (TxtSCPoNo.Text != "")
                    //{
                    Callsearch("RecItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                    //}
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdDespatch_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                {
                    if (CmbDcType.Text == "With JobCard")
                    {
                        LblHelp2.Visible = true;
                    }
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                {
                    if (CmbDcType.Text == "WithOut JobCard")
                    {
                        LblHp1.Visible = true;
                    }
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 10)
                {
                    if (CmbDcType.Text == "WithOut JobCard")
                    {
                        LblHp2.Visible = true;
                    }
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                {
                    LblHp1.Visible = true;
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 2 || GrdDespatch.CurrentCell.ColumnIndex == 4 || GrdDespatch.CurrentCell.ColumnIndex == 5)
                {
                    ///  ChkPendingQty();
                }


                if (GrdDespatch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                {
                    //if (CmbDcType.Text == "Shearing")
                    //{
                    //    if (ShearingStockcheck() == false)
                    //    {
                    //        MessageBox.Show("Stock Qty Mismatched,Please Refresh the process");
                    //        GrdDespatch.CurrentRow.Cells["Qty"].Value = "0.00";
                    //        return;
                    //    }
                    //}
                }
                if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                    {
                        WeightCalNew();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                {
                    if (CmbDcType.Text == "With JobCard")
                    {
                        LblHelp2.Visible = false;
                    }
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                {
                    if (CmbDcType.Text == "Shearing")
                    {

                        ShearingStockcheck();
                        //if (ShearingStockcheck() == false)
                        //{
                        //    MessageBox.Show("Stock Qty Mismatched,Please Refresh the process");
                        //    GrdDespatch.CurrentRow.Cells["Qty"].Value = "0.00";
                        //    return;
                        //}
                    }
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 2 || GrdDespatch.CurrentCell.ColumnIndex == 4 || GrdDespatch.CurrentCell.ColumnIndex == 5)
                {
                    /// ChkPendingQty();
                }
                if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                    {
                        WeightCalNew();
                    }
                }


                if (GrdDespatch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
                if (GrdDespatch.CurrentCell.ColumnIndex >= 24)
                {
                    SubTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdDespatch, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                    {

                        if (TxtSCPoNo.Text != "")
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }

                        if (CmbDcType.Text == "Project SC Rework Item")
                        {
                            if (TxtSCPoNo.Text != "")
                            {
                                Callsearch("ToolFlowProcess");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.Show(this);
                            }
                        }
                        else if (CmbDcType.Text == "General")
                        {
                            if (TxtSCPoNo.Text == "")
                            {
                                MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                                return;
                            }
                        }
                    }
                    if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                    {
                        //if (TxtSCPoNo.Text != "")
                        //{

                        if (CmbDcType.Text == "Laser")
                        {
                            Callsearch("Laser");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("Sheet");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                        //}

                    }
                    if (GrdDespatch.CurrentCell.ColumnIndex == 12)
                    {
                        //if (TxtSCPoNo.Text != "")
                        //{
                        Callsearch("RecItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
                        //}


                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    if (GrdDespatch.RowCount > 1)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                            String JobCardNo, PartCode, RetItemCode, LayoutNo;
                            JobCardNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value);
                            PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                            RetItemCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                            LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);
                            SW.STRowDeleteNew(GrdDespatch);
                            InnerDataDelF2Outer(DtData1, JobCardNo, PartCode);
                            InnerDataDelF2Outer(DtData2, JobCardNo, PartCode);
                            InnerDataDelF25(DtData5, JobCardNo, RetItemCode, LayoutNo);
                            InnerDataDelF26(DtData6, JobCardNo, RetItemCode, LayoutNo);
                            InnerDataDelF2OTray(DtData7, JobCardNo, PartCode);
                        }
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdDespatch.Rows.Insert(GrdDespatch.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdDespatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelF26(DataTable DT1, String JobCardNo, String PartCode, String LayoutNo)
        {
            try
            {
                //String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);


                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                String VntIssueNo = com;


                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData6.Rows[j - 1][1].ToString() == PartCode) && (DtData6.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdIssue.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("IssueItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 || GrdIssue.CurrentCell.ColumnIndex == 9)
                {
                    GrdIssue.CurrentRow.Cells[6].ReadOnly = false;
                    InnerDataDtcheckDel(Dtcheck);
                    ChkStockQty();
                    CalExpQty();
                    ChkPendingQty();
                }

                SubTotal();

                if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdIssue.CurrentCell.ColumnIndex == 1)
                    {
                        LblInnHelp1.Visible = true;
                    }
                }
                if (GrdIssue.RowCount > 1)
                {
                    LblInnRowDel1.Visible = true;
                }
                else
                {
                    LblInnRowDel1.Visible = false;
                }
                //if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "")
                //{
                //    if (CmbDcType.Text == "With JobCard")
                //    {
                //        GrdIssue.CurrentRow.Cells[5].ReadOnly = true;
                //        GrdIssue.CurrentRow.Cells[6].ReadOnly = true;
                //    }
                //}
                //else
                //{
                //    GrdIssue.CurrentRow.Cells[5].ReadOnly = false;
                //    GrdIssue.CurrentRow.Cells[6].ReadOnly = false;
                //}
                if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7)
                {
                    InnerDataDtcheckDel(Dtcheck);
                    ChkStockQty();
                    CalExpQty();
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {


                SubTotal();

                if (GrdIssue.CurrentCell.ColumnIndex == 1)
                {
                    LblInnHelp1.Visible = false;
                }
                if (GrdIssue.RowCount > 1)
                {
                    LblInnRowDel1.Visible = true;
                }
                else
                {
                    LblInnRowDel1.Visible = false;
                }
                if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 || GrdIssue.CurrentCell.ColumnIndex == 9)
                {
                    InnerDataDtcheckDel(Dtcheck);
                    ChkStockQty();
                    ChkPendingQty();
                    CalExpQty();
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdIssue, 1, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
                    {

                        if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 || GrdIssue.CurrentCell.ColumnIndex == 9)
                        {
                            InnerDataDtcheckDel(Dtcheck);
                            ChkStockQty();
                            CalExpQty();
                        }


                        if (GrdIssue.CurrentCell.ColumnIndex == 1)
                        {

                            Callsearch("IssueItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }


                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode, IssueCode;
                    JobCardNo = TxtIssJobCardNo.Text;
                    PartCode = TxtIssPartCode.Text;
                    IssueCode = Convert.ToString(GrdIssue.CurrentRow.Cells[1].Value);
                    SW.STRowDelete(GrdIssue);
                    InnerDataDelF2(DtData1, JobCardNo, PartCode, IssueCode);
                }
                SW.SWRowHeaderNo(GrdIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOperation.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Operation");

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOperation.CurrentCell.ColumnIndex == 0)
                {
                    LblInnHelp2.Visible = true;
                }
                if (GrdOperation.RowCount > 1)
                {
                    LblInnRowDel2.Visible = true;
                }
                else
                {
                    LblInnRowDel2.Visible = false;
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOperation.CurrentCell.ColumnIndex == 0)
                {
                    LblInnHelp2.Visible = false;
                }
                if (GrdOperation.RowCount > 1)
                {
                    LblInnRowDel2.Visible = true;
                }
                else
                {
                    LblInnRowDel2.Visible = false;
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdOperation, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Operation");

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode, OpCode;
                    JobCardNo = TxtOpJobCardNo.Text;
                    PartCode = TxtOpPartNo.Text;
                    OpCode = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                    if ((GrdOperation.Rows.Count - 2) == GrdOperation.CurrentRow.Index)
                    {
                        if (!GrdOperation.CurrentRow.IsNewRow)
                        {
                            if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                GrdOperation.Rows.Remove(GrdOperation.CurrentRow);
                                InnerDataOpDelF2(DtData2, JobCardNo, PartCode, OpCode);
                            }
                            else
                            {
                                return;
                            }
                        }
                    }
                    else if ((GrdOperation.Rows.Count > 1) && (OpCode != "")) MessageBox.Show("Select Last Operation  Row?", SW.strCompanyName);


                    //SW.STRowDelete(GrdOperation);

                }
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGridIssue(DataTable DataTab, String st)
        {
            try
            {
                //if (CmbDcType.Text == "WithOut JobCard")
                //{
                //    //if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) != String.Empty)
                //    //{
                //    String str = null;
                //    str = DataTab.ToString();

                //    if (st == "DtData1")
                //    {
                //        GrdIssue.Rows.Clear();
                //        int inti = 0;
                //        int intj = 0;
                //        intj = DataTab.Rows.Count;
                //        int intr = 0;
                //        intr = 0;

                //        for (inti = 0; inti <= intj - 1; inti++)
                //        {
                //            //{
                //            //    if ((DtData1.Rows[inti]["DesMemoNo"].ToString() == (TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text)) && (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value)))
                //            //    {
                //            GrdIssue.Rows.Add();

                //            GrdIssue.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Norms"].ToString();
                //            GrdIssue.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["IssueType"].ToString();
                //            GrdIssue.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["JobPndQuantity"].ToString();
                //            GrdIssue.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ExpectedQty"].ToString();
                //            GrdIssue.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Scrap"].ToString();
                //            intr += 1;
                //        }
                //        //}
                //        //}
                //    }
                //}
                //else
                //{


                String str = null;
                str = DataTab.ToString();

                if (st == "DtData1")
                {

                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    GrdIssue.Rows.Clear();
                    for (inti = 0; inti <= intj - 1; inti++)
                    {

                                String a = Convert.ToString(SW.STGenAccYear().ToString());
                        String b = Convert.ToString(a.Substring(2, 3).ToString());
                        String c = Convert.ToString(a.Substring(7, 2).ToString());
                        // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                        String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                        if ((DtData1.Rows[inti]["ItemCode"].ToString() == TxtIssPartCode.Text) && (DtData1.Rows[inti]["JobCardNo"].ToString() == TxtIssJobCardNo.Text))
                        {
                            GrdIssue.Rows.Add();
                            GrdIssue.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                            GrdIssue.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["IssueItemCode"].ToString();
                            GrdIssue.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IssueItemName"].ToString();
                            GrdIssue.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Norms"].ToString();
                            GrdIssue.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["IssueType"].ToString();
                            GrdIssue.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["JobPndQuantity"].ToString();
                            GrdIssue.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["IssueQuantity"].ToString();
                            GrdIssue.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Uom"].ToString();
                            GrdIssue.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Rate"].ToString();
                            GrdIssue.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Amount"].ToString();
                            GrdIssue.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ExpectedQty"].ToString();
                            GrdIssue.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Scrap"].ToString();
                            GrdIssue.Rows[intr].Cells[12].Value = DataTab.Rows[inti]["NCPB"].ToString();
                            GrdIssue.Rows[intr].Cells[13].Value = DataTab.Rows[inti]["Weight"].ToString();
                            intr += 1;
                        }

                    }

                    //if (GrdIssue.Rows.Count == 1)
                    //{
                    //    GrdIssue.Rows.Add();
                    //    GrdIssue.CurrentRow.Cells[1].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                    //    GrdIssue.CurrentRow.Cells[2].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemName"].Value);
                    //    GrdIssue.CurrentRow.Cells[7].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells["Uom"].Value);
                    //}

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
              //  String DesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = TxtIssJobCardNo.Text;
                        String PartCode = TxtIssPartCode.Text;

                        if ((DtData1.Rows[j - 1]["DesMemoNo"].ToString() == com && DtData1.Rows[j - 1]["JobCardNo"].ToString() == TxtIssJobCardNo.Text && DtData1.Rows[j - 1]["ItemCode"].ToString() == PartCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDtcheckDel(DataTable DT1)
        {
            try
            {
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (Convert.ToInt32(Dtcheck.Rows[j - 1]["Rowno"]) == Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1)
                        {
                            Dtcheck.Rows.Remove(Dtcheck.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelTray(DataTable DT7)
        {
            try
            {
               // String DesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);



                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String DesMemoNo = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                int j = 0;

                j = DT7.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = TxtJobcardNo.Text;
                        String PartCode = TxPartNo.Text;
                        String ReturnItemCode = TxtReturnItem.Text;


                        if ((DtData7.Rows[j - 1]["ItemCode"].ToString() == PartCode) & (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) &
                            (DtData7.Rows[j - 1]["ReturnItemCode"].ToString() == ReturnItemCode))
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        else if (DtData7.Rows[j - 1]["JobCardNo"].ToString() == "")
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDel8(DataTable DT2)
        {
            try
            {
                String DesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                int j = 0;

                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = TxtIssJobCardNo.Text;
                        String PartCode = TxtIssPartCode.Text;


                        if ((DtData3.Rows[j - 1]["FGItemCode"].ToString() == PartCode) & (DtData3.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
                        }
                        else if (DtData3.Rows[j - 1]["JobCardNo"].ToString() == "")
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool ChkInnerData(DataTable DataTab, String st, string RetCode, string JobCardNo)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdDespatch.CurrentRow.Cells["Uom"].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdIssue.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {

                        String a = Convert.ToString(SW.STGenAccYear().ToString());
                        String b = Convert.ToString(a.Substring(2, 3).ToString());
                        String c = Convert.ToString(a.Substring(7, 2).ToString());
                        // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                        String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                        if (((DtData1.Rows[inti]["DesMemoNo"].ToString() == com) & (DtData1.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }




        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String PartCode, String IssueCode)
        {
            try
            {

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                String VntDesMemoNo = com;

              //  String VntDesMemoNo = Convert.ToString( TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)) && (DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][3].ToString() == IssueCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGridTray(DataTable DataTab7, String st)
        {
            try
            {
                Boolean innerfill = true;
                if (Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab7.ToString();
                    if (st == "DtData7")
                    {
                        GrdTray1.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab7.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        if (intj > 0)
                        {
                            for (inti = 0; inti <= intj - 1; inti++)
                            {

                                String a = Convert.ToString(SW.STGenAccYear().ToString());
                                String b = Convert.ToString(a.Substring(2, 3).ToString());
                                String c = Convert.ToString(a.Substring(7, 2).ToString());
                                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                                if ((DtData7.Rows[inti]["DesMemoNo"].ToString() == com) &&
                                    (DtData7.Rows[inti]["ItemCode"].ToString() == TxPartNo.Text) &&
                                    (DtData7.Rows[inti]["JobCardNo"].ToString() == TxtJobcardNo.Text))
                                {
                                    GrdTray1.Rows.Add();
                                    GrdTray1.Rows[intr].Cells[0].Value = DtData7.Rows[inti]["TrayCode"].ToString();
                                    GrdTray1.Rows[intr].Cells[1].Value = DtData7.Rows[inti]["TrayName"].ToString();
                                    GrdTray1.Rows[intr].Cells[2].Value = DtData7.Rows[inti]["Qty"].ToString();
                                    intr += 1;
                                    innerfill = false;
                                   // ChkTray.Checked = true;
                                    LinkTray.Visible = true;
                                }
                            }
                        }
                        if (innerfill == true)
                        {
                            //DataSet DS = new DataSet();
                            //DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtOpPartNo.Text, "", "", TxtSCPoNo.Text, "", Dtcheck);
                            //if (DS.Tables[0].Rows.Count > 0)
                            //{
                            //    for (inti = 0; inti < DS.Tables[0].Rows.Count; inti++)
                            //    {
                            //        GrdOperation.Rows.Add();
                            //        GrdOperation.Rows[intr].Cells[0].Value = DS.Tables[0].Rows[inti]["OperationCode"].ToString();
                            //        GrdOperation.Rows[intr].Cells[1].Value = DS.Tables[0].Rows[inti]["OperationName"].ToString();
                            //        GrdOperation.Rows[intr].Cells[2].Value = DS.Tables[0].Rows[inti]["Rate"].ToString();
                            //        intr += 1;
                            //    }

                            //}
                        }
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGridOp(DataTable DataTab2, String st, String Groupcode, String IssueItemcode)
        {
            try
            {
                Boolean innerfill = true;
                if (Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData2")
                    {
                        GrdOperation.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        if (intj > 0)
                        {
                            for (inti = 0; inti <= intj - 1; inti++)
                            {

                                String a = Convert.ToString(SW.STGenAccYear().ToString());
                                String b = Convert.ToString(a.Substring(2, 3).ToString());
                                String c = Convert.ToString(a.Substring(7, 2).ToString());
                                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                                if ((DtData2.Rows[inti]["DesMemoNo"].ToString() == com) && (DtData2.Rows[inti]["ItemCode"].ToString() == TxtOpPartNo.Text) && (DtData2.Rows[inti]["JobCardNo"].ToString() == TxtOpJobCardNo.Text))
                                {
                                    GrdOperation.Rows.Add();
                                    GrdOperation.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["OperationCode"].ToString();
                                    GrdOperation.Rows[intr].Cells[1].Value = DataTab2.Rows[inti]["OperationName"].ToString();
                                    GrdOperation.Rows[intr].Cells[2].Value = DataTab2.Rows[inti]["Rate"].ToString();
                                    //GrdOperation.Rows[intr].Cells[3].Value = DataTab2.Rows[inti]["ColorName"].ToString();
                                    GrdOperation.Rows[intr].Cells[3].Value = DataTab2.Rows[inti]["ColorCode"].ToString();
                                    GrdOperation.Rows[intr].Cells[4].Value = SW.SWGet_Name("ColorName", "Tbl_Color", "ColorName", Convert.ToString(GrdOperation.Rows[intr].Cells[3].Value));
                                    GrdOperation.Rows[intr].Cells[5].Value = DataTab2.Rows[inti]["opno"].ToString();
                                    intr += 1;
                                    innerfill = false;

                                }
                            }
                        }
                        if (innerfill == true)
                        {
                            DataSet DS = new DataSet();
                            //string po = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                            DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtOpPartNo.Text, Groupcode, IssueItemcode, TxtSCPoNo.Text, "", Dtcheck);
                            if (DS.Tables[0].Rows.Count > 0)
                            {
                                for (inti = 0; inti < DS.Tables[0].Rows.Count; inti++)
                                {
                                    GrdOperation.Rows.Add();
                                    GrdOperation.Rows[intr].Cells[0].Value = DS.Tables[0].Rows[inti]["OperationCode"].ToString();
                                    GrdOperation.Rows[intr].Cells[1].Value = DS.Tables[0].Rows[inti]["OperationName"].ToString();
                                    GrdOperation.Rows[intr].Cells[2].Value = DS.Tables[0].Rows[inti]["Rate"].ToString();
                                    //GrdOperation.Rows[intr].Cells[3].Value = DataTab2.Rows[inti]["ColorName"].ToString();
                                    GrdOperation.Rows[intr].Cells[3].Value = DS.Tables[0].Rows[inti]["ColorCode"].ToString();
                                    GrdOperation.Rows[intr].Cells[4].Value = SW.SWGet_Name("ColorName", "Tbl_Color", "ColorName", Convert.ToString(GrdOperation.Rows[intr].Cells[3].Value));
                                    GrdOperation.Rows[intr].Cells[5].Value = DS.Tables[0].Rows[inti]["opno"].ToString();
                                    intr += 1;
                                }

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

        private void InnerDataOpDel(DataTable DT2)
        {
            try
            {

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                String DesMemoNo = com;
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = TxtOpJobCardNo.Text;
                        String PartCode = TxtOpPartNo.Text;

                        if ((DtData2.Rows[j - 1][0].ToString() == DesMemoNo & DtData2.Rows[j - 1][1].ToString() == JobCardNo & DtData2.Rows[j - 1][2].ToString() == PartCode))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataOpDelF2(DataTable DT2, String JobCardNo, String PartCode, String OpCode)
        {
            try
            {
                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                String VntDesMemoNo = com;
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][2].ToString() == PartCode)) && (DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][3].ToString() == OpCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkStockQty()
        {
            String JobCardNo, MatCode, Type, PartNo, ReqType = "";
            Double IssQty, StkQty, SfItemStk;
            StkQty = 0;
            IssQty = 0;

            DataTable DtItemStock = new DataTable();
            DataTable DtOldStock = new DataTable();

            for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
                {
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    PartNo = TxtIssPartCode.Text;
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                    ReqType = SW.SWGet_Name("ReqFor", "Tbl_MatReqDt", "JobCardNo", JobCardNo);
                    string kanbanReqType = SW.SWGet_Name("jobcardType", "viwjobcard", "JobCardNo", JobCardNo);
                    //string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                    string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                   
                    
                    string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "ItemCode", MatCode);
                    if(MaterialType == "")
                    {
                         String EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo);
                         if (EqualItemCode != "")
                         {
                             MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "EqualItemCode", EqualItemCode);
                         }
                    }
                    /////////////////////////////////////
                    String FlwproItemCheck, MainInternalWo = "";
                    Type = SW.SWGet_Name("MainGroup", "Tbl_itemhd", "itemcode", MatCode);
                    FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", PartNo, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                    string IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                    MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", PartNo);
                    DataTable Tool = new DataTable();
                    if (IssueSc == "Yes")
                    {
                        Tool = BL.MatReqselect("ToolMainPartSCDC", "", MainInternalWo, "", PartNo, "", "", MdlAuto.SystemIP);
                        if (Tool.Rows.Count > 0)
                        {
                            if (FlwproItemCheck == "Subcontractor")
                            {
                                DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                            }
                        }
                    }
                    /////////////////////////////////////
                     if (Type == "SF" || Type == "PA" || Type == "FG" || Type == "SA")
                    //if (Type == "SF" || Type == "PA" || Type == "FG" || Type == "SA")
                    {
                        DtItemStock = BL.SelectSCDc("", "ItemPartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    }
                    else if (Sch == "1" && CmbDcType.Text == "Discrete")
                    {
                        DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        
                    }
                    else if (Sch == "0" && CmbDcType.Text == "Discrete")
                    {
                        DtItemStock = BL.SelectSCDc("", "ItemStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    }
                    //else if (ReqType.ToUpper() == "INHOUSE" || kanbanReqType == "Labour" )
                    else if (ReqType.ToUpper() == "INHOUSE" )
                    {
                        DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    }
                     else if (MaterialType.ToUpper() == "CUSTOMER MATERIAL")
                     {
                         DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                     }
                     else if (ReqType.ToUpper() == "SUBCONTRACTOR" || ReqType.ToUpper() == "BOTH")
                     {

                         DtItemStock = BL.SelectSCDc("", "ItemStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, MaterialType, "", "", Dtcheck, DtPOcheck, DtData2);
                     }

                     else
                     {
                         MessageBox.Show("Available Stock Qty is 0", SW.strCompanyName);
                         GrdIssue.Rows[i].Cells[6].Value = "0.0";
                     }

                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }
                    if (BtnSubmit.Text == "&Submit")
                    {
                        //if (IssQty > StkQty)
                        //{
                        //    MessageBox.Show("Available Stock Qty is ::" + StkQty, SW.strCompanyName);
                        //    GrdIssue.Rows[i].Cells[6].Value = "0.0";
                        //}
                    }
                    else
                    {
                        DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        if (DtOldStock.Rows.Count > 0)
                        {
                            OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
                        }
                        if (IssQty > (StkQty + OldQty))
                        {
                            MessageBox.Show("Available Stock Qty is ::" + (StkQty + OldQty), SW.strCompanyName);
                            GrdIssue.Rows[i].Cells[6].Value = "0.0";
                        }
                    }
                }
                else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Subcontractor Item")
                {
                    StkQty = 0;
                    IssQty = 0;
                    SfItemStk = 0;
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);

                    DtItemStock = BL.SelectSCDc("Subcontractor Item", "ReworkStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }

                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (IssQty > StkQty)
                        {
                            MessageBox.Show("Available Stock Qty is ::" + (StkQty), SW.strCompanyName);
                            GrdIssue.Rows[i].Cells[6].Value = "0.0";
                        }
                    }
                    else
                    {
                        DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        if (DtOldStock.Rows.Count > 0)
                        {
                            OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
                        }
                        if (IssQty > (StkQty + OldQty))
                        {
                            MessageBox.Show("Available Stock Qty is ::" + (StkQty + OldQty), SW.strCompanyName);
                            GrdIssue.Rows[i].Cells[6].Value = "0.0";
                        }
                    }
                }
                else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
                {
                    StkQty = 0;
                    IssQty = 0;
                    SfItemStk = 0;
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);

                    string ProdType = SW.SWGet_Name("ProductType", "viwjobcard", "JobCardNo", JobCardNo);
                    if (ProdType != "NPD")
                    {
                        DtItemStock = BL.SelectSCDc("", "PartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        if (DtItemStock.Rows.Count > 0)
                        {
                            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                        }
                        SfItemStk = 0;

                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (IssQty > (StkQty))
                            {
                                MessageBox.Show("Available Stock Qty is ::" + (StkQty + SfItemStk), SW.strCompanyName);
                                GrdIssue.Rows[i].Cells[6].Value = "0.0";
                            }
                        }
                        else
                        {
                            DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                            if (DtOldStock.Rows.Count > 0)
                            {
                                OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
                            }
                            //if (IssQty > (StkQty + OldQty))
                            //{
                            //    MessageBox.Show("Available Stock Qty is ::" + (StkQty + SfItemStk + OldQty), SW.strCompanyName);
                            //    GrdIssue.Rows[i].Cells[6].Value = "0.0";
                            //}
                        }
                    }
                }
            }
        }

        private bool ChkStockQtyNew()
        {
            bool chk = true;
            String JobCardNo, MatCode, Type, PartNo, ReqType = "";
            Double IssQty, StkQty;
            StkQty = 0;
            IssQty = 0;

            DataTable DtItemStock = new DataTable();
            DataTable DtOldStock = new DataTable();

            for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
                {
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    PartNo = TxtIssPartCode.Text;
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                    ReqType = SW.SWGet_Name("ReqFor", "Tbl_MatReqDt", "JobCardNo", JobCardNo);
                    string kanbanReqType = SW.SWGet_Name("jobcardType", "viwjobcard", "JobCardNo", JobCardNo);
                    Type = SW.SWGet_Name("MainGroup", "Tbl_itemhd", "itemcode", MatCode);
                    string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "ItemCode", MatCode);
                    if (Type == "SF" || Type == "PA" || Type == "FG" || Type == "SA")
                    {
                        DtItemStock = BL.SelectSCDc("", "ItemPartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    }
                    else if (ReqType.ToUpper() == "INHOUSE")
                    //else if (ReqType == "InHouse" || kanbanReqType == "Labour")
                    {
                        DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    }
                    else if (MaterialType.ToUpper() == "CUSTOMER MATERIAL")
                    {
                        DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    }
                    else if (ReqType.ToUpper() == "SUBCONTRACTOR" || ReqType.ToUpper() == "BOTH")
                    {
                        DtItemStock = BL.SelectSCDc("", "ItemStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, MaterialType, "", "", Dtcheck, DtPOcheck, DtData2);
                    }

                    else
                    {
                        MessageBox.Show("Available Stock Qty is 0", SW.strCompanyName);
                        GrdIssue.Rows[i].Cells[6].Value = "0.0";
                    }

                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }
                    if (IssQty > StkQty + IssQty)
                    {
                        MessageBox.Show("Available Stock Qty is ::" + StkQty, SW.strCompanyName);
                        chk = false;
                        return chk;
                    }
                }
                else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Subcontractor Item")
                {
                    StkQty = 0;
                    IssQty = 0;
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);

                    DtItemStock = BL.SelectSCDc("Subcontractor Item", "ReworkStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }

                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (IssQty > StkQty)
                        {
                            MessageBox.Show("Available Stock Qty is ::" + (StkQty), SW.strCompanyName);
                            GrdIssue.Rows[i].Cells[6].Value = "0.0";
                        }
                    }
                    else
                    {
                        DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        if (DtOldStock.Rows.Count > 0)
                        {
                            OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
                        }
                        if (IssQty > (StkQty + OldQty + IssQty))
                        {
                            MessageBox.Show("Available Stock Qty is ::" + (StkQty + OldQty), SW.strCompanyName);
                            GrdIssue.Rows[i].Cells[6].Value = "0.0";
                        }
                    }
                }
                else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
                {
                    StkQty = 0;
                    IssQty = 0;
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                    string ProdType = SW.SWGet_Name("ProductType", "viwjobcard", "JobCardNo", JobCardNo);
                    if (ProdType != "NPD")
                    {
                        DtItemStock = BL.SelectSCDc("", "PartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                        if (DtItemStock.Rows.Count > 0)
                        {
                            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                        }

                        if (IssQty > (StkQty + IssQty))
                        {
                            MessageBox.Show("Available Stock Qty is ::" + (StkQty), SW.strCompanyName);
                            chk = false;
                            return chk;
                        }
                    }
                }
            }
            return chk;
        }


        private void CalExpQty()
        {
            Double IssQty = 0.0000, Norms = 0.0000, ExpQty = 0.0000, Rate = 0, Weightqty = 0.0000;
            String Type; String IssueItemcode;
            for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            {
                Type = Convert.ToString(GrdIssue.Rows[i].Cells[0].Value);
                IssueItemcode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                Norms = Convert.ToDouble(GrdIssue.Rows[i].Cells[3].Value);
                Rate = Convert.ToDouble(GrdIssue.Rows[i].Cells[8].Value);
                Weightqty = Convert.ToDouble(GrdIssue.Rows[i].Cells[13].Value);
                DataSet DS = new DataSet();

                DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtIssPartCode.Text, Type, IssueItemcode, TxtSCPoNo.Text, "", Dtcheck);
                if (DS.Tables[0].Rows.Count > 0)
                {


                    for (int j = 0; j < DS.Tables[0].Rows.Count; j++)
                    {


                        if (DS.Tables[0].Rows[i]["ratetype"].ToString() == "Direct")
                        {
                            GrdIssue.Rows[i].Cells[9].Value = IssQty * Rate;
                        }
                        else
                        {
                            GrdIssue.Rows[i].Cells[9].Value = Weightqty * Rate;
                        }
                  
                    }

                }
     
                String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                String[] sps1;
                sps1 = sp1.Split("-".ToCharArray());
                GrdIssue.Rows[i].Cells[10].Value = IssQty.ToString();


                if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
                {
                    GrdIssue.Rows[i].Cells[10].Value = IssQty.ToString();
                }
                else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
                {


                    String MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);

                    double NCPB = 1;
                    NCPB = Convert.ToDouble(GrdIssue.Rows[i].Cells[12].Value);
                    // NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", sp1, "MaterialCode", MatCode, "", ""));
                    if (NCPB == 0)
                    {
                        NCPB = 1;
                    }

                    String GroupCode = SW.SWGet_Name("MainGroup", "ViwItemApprovals", "ItemCode", MatCode);
                    if (NCPB > 1)
                    {
                        ExpQty = Math.Floor(IssQty * NCPB);
                        GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
                    }

                    else
                    {
                        if (CmbDcType.Text == "Discrete")
                        {
                            //string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                            string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                            if (Sch == "1")
                            {
                                ExpQty = Math.Floor(IssQty);
                                GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
                               
                            }
                            else
                            {
                                ExpQty = Math.Round(IssQty / Norms);
                                GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
                            }
                        }
                        else
                        {
                            ExpQty = Math.Floor(IssQty / Norms);
                            GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
                        }
                    }
                }
            }
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelF2Outer(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                String VntDesMemoNo = com;


            
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (DT1 == DtData1)
                        {
                            if ((DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                            }
                        }
                        else if (DT1 == DtData2)
                        {
                            if ((DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                            }
                        }
                        j -= 1;
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelF2OTray(DataTable DT7, String JobCardNo, String PartCode)
        {
            try
            {

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                String VntDesMemoNo = com;

               // String VntDesMemoNo = Convert.ToString(TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT7.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (DT7 == DtData7)
                        {
                            if ((DtData7.Rows[j - 1]["DesMemoNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo))
                                && (DtData7.Rows[j - 1]["DesMemoNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["ItemCode"].ToString() == PartCode)))
                            {
                                DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                            }
                        }
                        else if (DT7 == DtData7)
                        {
                            if ((DtData7.Rows[j - 1]["DesMemoNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo))
                               && (DtData7.Rows[j - 1]["DesMemoNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["ItemCode"].ToString() == PartCode)))
                            {
                                DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                            }
                        }
                        j -= 1;
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDespatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSchDate.Text != "")
                {
                    if (SW.EntryDtChk("Schedule Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSchDate.Text), "Despatch Date") == false)
                    {
                        TxtSchDate.Text = "";
                        TxtSchDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCPoDate.Text != "")
                {
                    if (SW.EntryDtChk("SubContractor PO Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSCPoDate.Text), "Despatch Date") == false)
                    {
                        TxtSCPoDate.Text = "";
                        TxtSCPoDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSubDc_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Stores", "Subcontractor DC");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    DataTable DtItemStock = new DataTable();
                    DataTable DtOldStock = new DataTable();
                    double POQty = 0; DtPOcheck.Clear();
                    AutoComplete();

                    //DataTable dt = new DataTable();
                    //dt = BL.SelectSCDcTray("TrayCheck");
                    //string Tray = Convert.ToString(dt.Rows[0]["ScdcTrayApplicable"]);

                    if (TxtVehicleNo.Text == "")
                    {
                        MessageBox.Show("VehicleNo Should Not Be Empty");
                        return;
                    }

                    else
                    {

                    }


                    if (CmbDcType.Text != "Shearing" && CmbDcType.Text != "Warehouse" && CmbDcType.Text != "Subcontractor Item" && CmbDcType.Text != "Discrete")
                    {
                        for (int n = 0; n < GrdDespatch.RowCount - 1; n++)
                        {
                            DtPOcheckDRow1 = DtPOcheck.NewRow();
                            DtPOcheckDRow1["PONO"] = TxtSCPoNo.Text;
                            DtPOcheckDRow1["ItemCode"] = Convert.ToString(GrdDespatch.Rows[n].Cells["ItemCode"].Value);
                            DtPOcheckDRow1["DcQty"] = Convert.ToDouble(GrdDespatch.Rows[n].Cells["RetQty"].Value);
                            DtPOcheck.Rows.Add(DtPOcheckDRow1);

                            DtItemStock = BL.SelectSCDc("", "POQtyCheck", TxtLocationCode.Text, Convert.ToString(GrdDespatch.Rows[n].Cells["ItemCode"].Value), TxtSCPoNo.Text, "", "", "", Dtcheck, DtPOcheck, DtData2);
                            if (DtItemStock.Rows.Count > 0)
                            {

                                POQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                            }
                            else
                            {
                                DtItemStock = BL.SelectSCDc("", "POQty", TxtLocationCode.Text, Convert.ToString(GrdDespatch.Rows[n].Cells["ItemCode"].Value), TxtSCPoNo.Text, "", "", "", Dtcheck, DtPOcheck, DtData2);
                                if (DtItemStock.Rows.Count > 0)
                                {
                                    String Schedule = SW.SWGet_Name("Schedule", "Tbl_SCPOHd", "PONo", TxtSCPoNo.Text);
                                    if (Schedule == "1")
                                    {
                                        MessageBox.Show("Available Shedule Qty is ::" + Convert.ToDouble(DtItemStock.Rows[0]["Qty"]), SW.strCompanyName);
                                    }
                                    else
                                    {

                                        MessageBox.Show("Available PO Qty is ::" + Convert.ToDouble(DtItemStock.Rows[0]["Qty"]), SW.strCompanyName);
                                    }
                                    return;
                                }
                                //else
                                //{
                                //    MessageBox.Show("Available PO Qty is :: 0 ", SW.strCompanyName);
                                //    return;
                                //}
                            }
                        }
                    }
                    else if (CmbDcType.Text == "Warehouse")
                    {
                        for (int n = 0; n < GrdDespatch.RowCount - 1; n++)
                        {
                            String WareHouseItem = Convert.ToString(GrdDespatch.Rows[n].Cells["ItemCode"].Value);
                            String WareHouseMGrnNo = Convert.ToString(GrdDespatch.Rows[n].Cells["MGrnNo"].Value);
                            Double WareHouseQty = Convert.ToDouble(GrdDespatch.Rows[n].Cells["Qty"].Value);
                            DtItemStock = BL.SelectSCDc("", "WareHouseQty", TxtLocationCode.Text, WareHouseItem, WareHouseMGrnNo, "", "", "", Dtcheck, DtPOcheck, DtData2);
                            if (DtItemStock.Rows.Count > 0)
                            {
                                POQty = Convert.ToDouble(DtItemStock.Rows[0]["Quantity"]);
                            }
                            if (POQty < WareHouseQty)
                            {
                                MessageBox.Show("Available  Qty is ::" + Convert.ToDouble(DtItemStock.Rows[0]["Quantity"]), SW.strCompanyName);
                                return;
                            }
                        }
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (MdlAuto.UNAPPROVEDVENDOR == "1")
                    {
                        MessageBox.Show("Update Not Allowed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    //string aa = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedVendor"]).ToString();
                    //string bb = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedtrue"]).ToString();
                    //string cc = Convert.ToString(ConfigurationManager.AppSettings["UnApprovedfalse"]).ToString();
                    //if (aa == bb)
                    //{
                    //    MessageBox.Show("Update Not Allowed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //    return;
                    //}
                    //else if (aa == cc)
                    //{


                    if (BtnSubmit.Text == "&Update")
                    {
                        if (SW.ChkReverseData("Despatch Memo No", "Tbl_GateOutwardDt", "TransNo", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "Type", Scdc, "Gate OutWard") == false)
                        {
                            return;
                        }
                        if (SW.ChkReverseData("Despatch Memo No", "Tbl_SCGrnDc", "DCNo", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "", "", "Goods Receipt Note(SubContractor)") == false)
                        {
                            return;
                        }
                        if (SW.ChkReverseData("Despatch Memo No", "Tbl_SCGrnHd", "ShearingDCNo", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "", "", "Goods Receipt Note(SubContractor)") == false)
                        {
                            return;
                        }
                    }
                    //}
                }


                if (CmbDcType.Text == "General" || CmbDcType.Text == "Discrete"||CmbDcType.Text ==  "Subcontractor Item")
                {
                    //GrdDespatch.Tag = "SSSOOOOSOOOOSSNOOOOOO";
                    GrdDespatch.Tag = "SSSOOSOOOOOOSSNOOOOOOOOOOOOOOOOOOOOOOOOOO";
                    GrdIssue.Tag = "OSSOOONOOOOOOO";
                    GrdOperation.Tag = "SSOOOO";

                    if (ChkInnerGridScrepQty(DtData2) == false)
                    {
                        return;
                    }
                }
                else
                {
                    // GrdDespatch.Tag = "OSSOONOSOOOOOOOOOOOOO";
                    GrdDespatch.Tag = "OSSONSOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                    GrdIssue.Tag = "OOOOOOOOOOOOOO";
                    GrdOperation.Tag = "OOOOOO";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdDespatch))
                    {
                        if (SW.SWGridValidate(GrdIssue))
                        {
                            if (BtnSubmit.Text == "&Submit")
                            {
                                if (CmbDcType.Text == "General")
                                {
                                    if (ChkStockQtyNew() == false)
                                    {
                                        MessageBox.Show("Stock Qty Mismatched");
                                        return;
                                    }
                                }

                            }
                            if (SW.SWGridValidate(GrdOperation))
                            {
                                if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
                                {

                                    if (CmpStockType.Text == "")
                                    {
                                        MessageBox.Show("Stock Type should Not be emptry");
                                        return;
                                    }
                                    if (CmpStockType.Text == "Customer")
                                    {
                                        if (TxtCustomerCode.Text == "")
                                        {
                                            MessageBox.Show("CustomerCode should Not be emptry");
                                            return;
                                        }
                                    }
                                    ShearingStockcheck();
                                    //if (CheckInner() == false)
                                    //{
                                    //    return;
                                    //}

                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        if (ErrorResult == "No Error")
                                        {
                                            StrAction = "Save";
                                            BtnSubmit.Text = "&Submit";
                                        }
                                    }
                                }


                                //else if (CmbDcType.Text == "General" || CmbDcType.Text == "Subcontractor Item")
                                //{

                                //    DataTable dt = new DataTable();
                                //    dt = BL.SelectSCDcTray("TrayCheck");
                                //    string Tray = Convert.ToString(dt.Rows[0]["ScdcTrayApplicable"]);
                                //    if (Tray == "Yes")
                                //    {
                                //        for (int i = 0; i < GrdIssue.RowCount - 1; i++)
                                //        {
                                //            if ((Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material" && Convert.ToString(GrdIssue.Rows[i].Cells[1].Value).Substring(3, 2) == "BL") || Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
                                //            {
                                //                if (SW.SWGridValidate(GrdTray1))
                                //                {

                                //                    //return;
                                //                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                //                    {
                                //                        ChangeRecord(StrAction);
                                //                        if (ErrorResult == "No Error")
                                //                        {
                                //                            StrAction = "Save";
                                //                            BtnSubmit.Text = "&Submit";
                                //                        }
                                //                    }
                                //                }
                                //            }
                                //            else
                                //            {

                                //                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                //                {
                                //                    ChangeRecord(StrAction);
                                //                    if (ErrorResult == "No Error")
                                //                    {
                                //                        StrAction = "Save";
                                //                        BtnSubmit.Text = "&Submit";
                                //                    }
                                //                }
                                //            }
                                //        }



                                //        //if (ValidateGrdIssue())
                                //        //{
                                //        //    return;
                                //        //}

                                //    }
                                //    else
                                //    {
                                //        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                //        {
                                //            ChangeRecord(StrAction);
                                //            if (ErrorResult == "No Error")
                                //            {
                                //                StrAction = "Save";
                                //                BtnSubmit.Text = "&Submit";
                                //            }
                                //        }
                                //    }
                                ////}


                                else
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        if (ChkInnerStockQty() == false)
                                        {
                                            return;
                                        }
                                        ChangeRecord(StrAction);
                                        if (ErrorResult == "No Error")
                                        {
                                            StrAction = "Save";
                                            BtnSubmit.Text = "&Submit";
                                        }
                                    }
                                }


                            }
                            else
                            {
                                TxtDesMemoNo.SelectAll();
                            }
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Subcontractor DC");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    GrdOperation.Rows.Clear();
                    GrdIssue.Rows.Clear();
                    GrdDespatch.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    DTP1.Value = DateTime.Now;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    // FillGrid();
                    CmbDcType.Enabled = true;
                    CmbDcType.Text = "General";
                    DtData5.Rows.Clear();
                    TxtRemarks.Clear();
                    DtData6.Rows.Clear();
                    DtData7.Rows.Clear();
                    GrdTray1.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSDesMemoNo.Clear();
                TxtSJobCard.Clear();
                TxtSSCCode.Clear();
                TxtSSCName.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSDesMemoNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("SCDc");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should not be Empty", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDesMemoNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SCDc");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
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
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }

                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SCDc");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdFillGrid.Rows.Clear();
                //if (TxtSDesMemoNo.Text != "")
                //{
                //    DataSet DS = new DataSet();
                //    DS = BL.SelectSCDcDS(FrmViewNew.listvar, "SelectHD", "", "", "", "","","");
                //    int row = DS.Tables[0].Rows.Count;
                //    if (row>0)
                //    {
                //        for(int i=0;i<row;i++)
                //        {
                //            GrdFillGrid.Rows.Add();
                //            GrdFillGrid.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DesMemoNo"].ToString();
                //            GrdFillGrid.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["DesMemoDate"]).ToString("dd/MM/yyyy");
                //            GrdFillGrid.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubContCode"].ToString();
                //            GrdFillGrid.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubContName"].ToString();
                //        }
                //    }
                //}
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_Leave(object sender, EventArgs e)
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

        private void GrdFillGrid_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) != "" || Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) != null)
                {

                    if (GrdFillGrid.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Subcontractor DC");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                        string[] no = sp.Split('/');
                        TxtDesMemoNo.Text = no[0].Substring(no[0].Length - 9, 9);
                        TxtDesMemoNo.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                        TxtAccYear.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value);
                        ChkRework.Enabled = false;



                        string type = SW.SWGet_Name("DCType", "tbl_scdchd", "DesMemoNo", sp);


                        if (type == "General")
                        {
                            //string ewaybill = SW.SWGet_Name("Ewaybillno", "tbl_scdchd", "DesMemoNo", sp);

                            //string dcno = SW.SWGet_Name("dcno", "tbl_scgrndt", "dcno", sp);



                            //if (ewaybill == "" && dcno == "")
                            //{
                            DisplayHeaderTable(sp);
                            DisplayDtTable(sp);
                            DisplayIssueTable(sp, "SelectIssue");
                            DisplayOperationTable(sp, "SelectOp");
                            DisplayTrayTable(sp, "SelectTray");
                            DisplayMGRNNOTable(sp, "SelectMGrnno");
                            DisplayInnerTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                            TbSubDc.SelectedTab = Add;
                            SW.SWFormButtonStatus(this, "Update");
                            BtnSubmit.Enabled = true;
                            TbSubDc.Focus();
                            //}


                            //else if (dcno != "")
                            //{
                            //    MessageBox.Show("Already  moved scgrn '" + sp + "' ");
                            //    return;
                            //}

                            //else
                            //{
                            //    MessageBox.Show("EwaybillNo Generated Not Allowed in '" + sp + "' ");
                            //    return;
                            //}
                        }


                        else if (type == "Warehouse")
                        {

                            //string ewaybill = SW.SWGet_Name("Ewaybillno", "tbl_scdchd", "DesMemoNo", sp);

                            //string dcno = SW.SWGet_Name("dcno", "Tbl_productionReqHd", "dcno", sp);



                            //if (ewaybill == "" && dcno == "")
                            //{
                            DisplayHeaderTable(sp);
                            DisplayDtTable(sp);
                            DisplayIssueTable(sp, "SelectIssue");
                            DisplayOperationTable(sp, "SelectOp");
                            DisplayTrayTable(sp, "SelectTray");
                            DisplayMGRNNOTable(sp, "SelectMGrnno");
                            DisplayInnerTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                            TbSubDc.SelectedTab = Add;
                            SW.SWFormButtonStatus(this, "Update");
                            BtnSubmit.Enabled = true;
                            //    TbSubDc.Focus();
                            //}


                            //else if (dcno != "")
                            //{
                            //    MessageBox.Show("Already  moved ProductionReq '" + sp + "' ");
                            //    return;
                            //}

                            //else
                            //{
                            //    MessageBox.Show("EwaybillNo Generated Not Allowed in '" + sp + "' ");
                            //    return;
                            //}

                        }


                        else
                        {

                            //string ewaybill = SW.SWGet_Name("Ewaybillno", "tbl_scdchd", "DesMemoNo", sp);

                            //string dcno = SW.SWGet_Name("ShearingDcNo", "Tbl_ScGrnDtShearing", "ShearingDcNo", sp);



                            //if (ewaybill == "" && dcno == "")
                            //  {
                            DisplayHeaderTable(sp);
                            DisplayDtTable(sp);
                            DisplayIssueTable(sp, "SelectIssue");
                            DisplayOperationTable(sp, "SelectOp");
                            DisplayTrayTable(sp, "SelectTray");
                            DisplayMGRNNOTable(sp, "SelectMGrnno");
                            DisplayInnerTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                            TbSubDc.SelectedTab = Add;
                            SW.SWFormButtonStatus(this, "Update");
                            BtnSubmit.Enabled = true;
                            TbSubDc.Focus();
                            //}


                            //else if (dcno != "")
                            //{
                            //    MessageBox.Show("Already  moved scgrn '" + sp + "' ");
                            //    return;
                            //}

                            //else
                            //{
                            //    MessageBox.Show("EwaybillNo Generated Not Allowed in '" + sp + "' ");
                            //    return;
                            //}

                            //}

                        }
                    }
                    else if (GrdFillGrid.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Subcontractor DC");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("Despatch Memo No", "Tbl_GateOutwardDt", "TransNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "Type", Scdc, "Gate OutWard"))
                        //{
                        //    if (SW.ChkReverseData("Despatch Memo No", "Tbl_SCGrnDc", "DCNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "", "", "Goods Receipt Note(SubContractor)"))
                        //    {
                        //        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //        {
                        //            String StrDeleteErrorResult;
                        //            DataTable DeleteDtData = new DataTable();
                        //            string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_ScDcHd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                        //            DeleteDtData = BL.SelectSCDc(Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "Delete", LocationCode, "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);
                        //            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        //            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                        //            TxtSDesMemoNo.Clear();
                        //            TxtSJobCard.Clear();
                        //            TxtSSCCode.Clear();
                        //            TxtSSCName.Clear();
                        //            TxtSLocCode.Clear();
                        //            TxtSLocName.Clear();
                        //            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        //            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        //            FillGrid();
                        //        }
                        //    }
                        //}




                        string type = SW.SWGet_Name("DCType", "tbl_scdchd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));


                        if (type == "General")
                        {

                            string ewaybill = SW.SWGet_Name("Ewaybillno", "tbl_scdchd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));


                            string dcno = SW.SWGet_Name("DcNo", "tbl_scgrndt", "DcNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));



                            if (ewaybill == "" && dcno == "")
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_ScDcHd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                                    DeleteDtData = BL.SelectSCDc(Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "Delete", LocationCode, "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                    TxtSDesMemoNo.Clear();
                                    TxtSJobCard.Clear();
                                    TxtSSCCode.Clear();
                                    TxtSSCName.Clear();
                                    TxtSLocCode.Clear();
                                    TxtSLocName.Clear();
                                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    FillGrid();
                                }
                            }


                            else if (dcno != "")
                            {
                                MessageBox.Show("Already  moved scgrn '" + Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) + "' ");
                                return;
                            }

                            else
                            {
                                MessageBox.Show("EwaybillNo Generated Not Allowed in '" + Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) + "' ");
                                return;
                            }
                        }

                        else if (type == "Warehouse")
                        {

                            string ewaybill = SW.SWGet_Name("Ewaybillno", "tbl_scdchd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));


                            string dcno = SW.SWGet_Name("dcno", "Tbl_productionReqHd", "dcno", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));



                            if (ewaybill == "" && dcno == "")
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_ScDcHd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                                    DeleteDtData = BL.SelectSCDc(Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "Delete", LocationCode, "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                    TxtSDesMemoNo.Clear();
                                    TxtSJobCard.Clear();
                                    TxtSSCCode.Clear();
                                    TxtSSCName.Clear();
                                    TxtSLocCode.Clear();
                                    TxtSLocName.Clear();
                                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    FillGrid();
                                }
                            }


                            else if (dcno != "")
                            {
                                MessageBox.Show("Already  moved ProductionReq '" + Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) + "' ");
                                return;
                            }

                            else
                            {
                                MessageBox.Show("EwaybillNo Generated Not Allowed in '" + Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) + "' ");
                                return;
                            }
                        }


                        else
                        {

                            string ewaybill = SW.SWGet_Name("Ewaybillno", "tbl_scdchd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));


                            string dcno = SW.SWGet_Name("ShearingDcNo", "Tbl_ScGrnDtShearing", "ShearingDcNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));


                            if (ewaybill == "" && dcno == "")
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_ScDcHd", "DesMemoNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                                    DeleteDtData = BL.SelectSCDc(Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "Delete", LocationCode, "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                    TxtSDesMemoNo.Clear();
                                    TxtSJobCard.Clear();
                                    TxtSSCCode.Clear();
                                    TxtSSCName.Clear();
                                    TxtSLocCode.Clear();
                                    TxtSLocName.Clear();
                                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    FillGrid();
                                }
                            }


                            else if (dcno != "")
                            {
                                MessageBox.Show("Already  moved scgrn '" + Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) + "' ");
                                return;
                            }

                            else
                            {
                                MessageBox.Show("EwaybillNo Generated Not Allowed in '" + Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value) + "' ");
                                return;
                            }
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSubDc_Activated(object sender, EventArgs e)
        {

            //String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            //if (Temp == "")
            //{
            //    MdlAuto.StrUpate = "1";
            //}
            //else
            //{
            //    MdlAuto.StrUpate = "1";
            //}
            //String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            //if (Temp1 == "")
            //{
            //    MdlAuto.StrDelete = "0";
            //}
            //else
            //{
            //    MdlAuto.StrDelete = "1";
            //}

            MdlAuto.StrDelete = "1";
            MdlAuto.StrUpate = "1";

        }

        private void GrdFillGrid_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFillGrid_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOpOk_Click(object sender, EventArgs e)
        {
            try
            {
                String RetItemCode, RetItemName;
                InnerDataOpDel(DtData2);
                int count = GrdOperation.RowCount;

                for (int i = 0; i < GrdOperation.RowCount - 1; i++)
                {
                    //String com = TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text;


                    String a = Convert.ToString(SW.STGenAccYear().ToString());
                    String b = Convert.ToString(a.Substring(2, 3).ToString());
                    String c = Convert.ToString(a.Substring(7, 2).ToString());
                    // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                    String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                    DRow2 = DtData2.NewRow();
                    DRow2["DesMemoNo"] = Convert.ToString(com);
                    DRow2["JobCardNo"] = TxtOpJobCardNo.Text;
                    DRow2["ItemCode"] = TxtOpPartNo.Text;
                    DRow2["OperationCode"] = Convert.ToString(GrdOperation.Rows[i].Cells[0].Value);
                    DRow2["OperationName"] = Convert.ToString(GrdOperation.Rows[i].Cells[1].Value);
                    DRow2["Rate"] = Convert.ToString(GrdOperation.Rows[i].Cells[2].Value);
                    DRow2["ColorCode"] = Convert.ToString(GrdOperation.Rows[i].Cells[3].Value);
                    DRow2["SINO"] = Convert.ToInt32(i + 1);
                    DRow2["RowNo"] = Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1;
                    DRow2["opno"] = Convert.ToString(GrdOperation.Rows[i].Cells[5].Value);

                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                MainVisibleStatus("Enable");
                GrpBoxOp.Visible = false;

                if (CmbDcType.Text == "NPD" || CmbDcType.Text == "Tool" || CmbDcType.Text == "Discrete")
                {
                    if (ChkRework.Checked == false)
                    {

                        if (GrdOperation.RowCount > 1)
                        {
                            String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                            String sp2 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemName"].Value);
                            // String[] sps1;
                            int RowCount = GrdOperation.RowCount;
                            //RetItemCode = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                            //RetItemName = SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                            GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = sp1.ToString();
                            GrdDespatch.CurrentRow.Cells["RetitemName"].Value = sp2.ToString();
                        }
                        int j = GrdDespatch.CurrentCell.RowIndex;
                        GrdDespatch.Rows[j].Cells["RetQty"].Selected = true;
                        GrdDespatch.CurrentCell = GrdDespatch.Rows[j].Cells["RetQty"];
                    }
                }
                else
                {
                    if (ChkRework.Checked == false && CmbDcType.Text!="Subcontractor Item" )
                    {

                        if (GrdOperation.RowCount > 1)
                        {

                            string OpTool = SW.SWGet_Name("SCItemOperation", "Tbl_StoresSettingScreen", "SCItemOperation", "Yes");
                            if (OpTool == "")
                            {
                                String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                                // String[] sps1;
                                int RowCount = GrdOperation.RowCount;
                                RetItemCode = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                                RetItemName = SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                                GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = RetItemCode.ToString();
                                GrdDespatch.CurrentRow.Cells["RetitemName"].Value = RetItemName.ToString();
                            }
                            else
                            {
                                String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                                // String[] sps1;
                                int RowCount = GrdOperation.RowCount;
                                RetItemCode = SW.SWGetTblFld("ItemCode", "T002_ToolFlowProcessInner", "ItemCode", sp1, "OperationCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                                RetItemName = SW.SWGetTblFld("ItemName", "T002_ToolFlowProcessInner", "ItemCode", sp1, "OperationCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                                GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = RetItemCode.ToString();
                                GrdDespatch.CurrentRow.Cells["RetitemName"].Value = RetItemName.ToString();
                            }
                        }
                        int j = GrdDespatch.CurrentCell.RowIndex;
                        GrdDespatch.Rows[j].Cells["RetQty"].Selected = true;
                        GrdDespatch.CurrentCell = GrdDespatch.Rows[j].Cells["RetQty"];
                    }
                    SubTotal();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOpCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpBoxOp.Visible = false;
                GrdDespatch.Visible = true;
                MainVisibleStatus("Enable");
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                DTP1.Visible = true;

                DTP3.Visible = true;
                LblHelp1.Visible = false;
                LblHelp2.Visible = false;
                LblDate.Visible = false;
                GrdOperation.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtIssueOk_Click(object sender, EventArgs e)
        {
            try
            {
                double ExpQty = 0;
                InnerDataDtcheckDel(Dtcheck);
                ChkStockQty();
                CalExpQty();
                ChkPendingQty();
                Amtwords = 0.00;


                if (SW.SWGridValidate(GrdIssue))
                {

                    #region Old code
                    //Double a = 0.0, VntQty = 0.0;
                    //int Itemcount = 0;
                    //VntQty = Convert.ToDouble(txtDcQty.Text);
                    //Itemcount = SW.ChkRecordsOne("Tbl_BomDt", "ItemCode", TxtIssPartCode.Text);
                    //if (Itemcount == 1)
                    //{
                    //    a = Convert.ToDouble(GrdIssue.Rows[0].Cells[10].Value);
                    //    if (Convert.ToDouble(VntQty) != a)
                    //    {
                    //        MessageBox.Show("Check the Expected Quantity:" + VntQty, SW.strCompanyName);
                    //        return;
                    //    }
                    //}


                    //for (int i = 0; i < GrdIssue.RowCount - 1; i++)
                    //{
                    //    if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
                    //    {
                    //        if (Convert.ToDouble(VntQty) != Convert.ToDouble(GrdIssue.Rows[0].Cells[10].Value))
                    //        {
                    //            MessageBox.Show("DC Qty and Excepted Qty Mismatched", SW.strCompanyName);
                    //            return;
                    //        }
                    //    }
                    //}
                    #endregion

                    InnerDataDel(DtData1);
                    InnerDataDel8(DtData3);
                    DataTable DT = new DataTable();
                    int count = GrdIssue.RowCount;






                    for (int i = 0; i < GrdIssue.RowCount - 1; i++)
                    {
                        if (Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value) > 0)
                        {

                            //String com = TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text;

                            String a = Convert.ToString(SW.STGenAccYear().ToString());
                            String b = Convert.ToString(a.Substring(2, 3).ToString());
                            String c = Convert.ToString(a.Substring(7, 2).ToString());
                            // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                            String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                            DRow1 = DtData1.NewRow();
                            DRow1["DesMemoNo"] = Convert.ToString(com);
                            DRow1["JobCardNo"] = TxtIssJobCardNo.Text;
                            DRow1["ItemCode"] = TxtIssPartCode.Text;
                            DRow1["GroupCode"] = Convert.ToString(GrdIssue.Rows[i].Cells[0].Value);
                            DRow1["IssueItemCode"] = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                            DRow1["IssueItemName"] = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
                            DRow1["Norms"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[3].Value);
                            DRow1["IssueType"] = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                            DRow1["JobPndQuantity"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[5].Value);
                            DRow1["IssueQuantity"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                            DRow1["Uom"] = Convert.ToString(GrdIssue.Rows[i].Cells[7].Value);
                            DRow1["Rate"] = Convert.ToString(GrdIssue.Rows[i].Cells[8].Value);
                            DRow1["Amount"] = Convert.ToString(GrdIssue.Rows[i].Cells[9].Value);
                            DRow1["ExpectedQty"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                            DRow1["SINo"] = Convert.ToInt32(i + 1);
                            DRow1["RowNo"] = Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1;
                            DRow1["Scrap"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[11].Value);
                            Amtwords = Amtwords + Convert.ToDouble(GrdIssue.Rows[i].Cells[9].Value);
                            if (MdlAuto.CompanyName != "Kusakabe India Private Limited")
                            {
                                if (i == 0)
                                {
                                    ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                                }
                                else if (ExpQty > Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value))
                                {
                                    ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                                }
                            }
                            else
                            {
                                if (i == 0)
                                {
                                    String MainInternalWo, PoQty = ""; Double PoQtyD = 0;
                                    DataTable DtGrdF = new DataTable();
                                    MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode",  TxtIssPartCode.Text);
                                    DtGrdF = BL.MatReqselect("ToolMainPartSCDC", "", MainInternalWo, "", TxtIssPartCode.Text, "", "", MdlAuto.SystemIP);
                                    if (DtGrdF.Rows.Count > 0)
                                    {
                                        PoQty=SW.SWGet_Name("Qty","Tbl_SCPODt","ItemCode", TxtIssPartCode.Text);
                                        if (!String.IsNullOrEmpty(PoQty))
                                        {
                                            PoQtyD = Convert.ToDouble(PoQty);
                                        }
                                        ExpQty = PoQtyD;
                                    }
                                    else
                                    {
                                        ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                                    }
                                }
                                else if (ExpQty > Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value))
                                {
                                    ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                                }
                            }

                            if (Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value) > 0 && Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value) == 0)
                            {
                                MessageBox.Show("Expteded Qty Misatched", SW.strCompanyName);
                                return;
                            }
                            DRow1["NCPB"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[12].Value);
                            DRow1["Weight"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[13].Value);
                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;

                            string JOBNo = Convert.ToString(TxtIssJobCardNo.Text);
                            DT = BL.MGRNselectSubDc(JOBNo, TxtIssPartCode.Text, Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value), TxtLocationCode.Text, Convert.ToString(com), Convert.ToString(GrdIssue.Rows[i].Cells[0].Value));
                            foreach (DataRow dr in DT.Rows)
                            {
                                // if (/* some condition */)
                                DtData3.Rows.Add(dr.ItemArray);
                                //new
                                int row = DtData3.Rows.Count;

                                if (row > 0)
                                {
                                    GrdMGrnno.Rows.Fixed = 1;
                                    GrdMGrnno.DataSource = DtData3;
                                    SW.SWRowHeaderNoComp(GrdMGrnno);

                                }
                                //end
                            }
                            DtcheckDRow1 = Dtcheck.NewRow();
                            DtcheckDRow1["ItemCode"] = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                            DtcheckDRow1["PndQty"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                            DtcheckDRow1["Rowno"] = Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1;
                            Dtcheck.Rows.Add(DtcheckDRow1);
                            if (DT.Rows.Count > 0)
                            {
                                GrdDespatch.CurrentRow.Cells[22].Value = DT.Rows[i]["GRNNo"].ToString();



                           
                                GrdDespatch.CurrentRow.Cells[23].Value = Convert.ToString(GrdIssue.Rows[i].Cells[9].Value);

                                string TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "itemcode", TxtIssPartCode.Text);

                                string taxcode = SW.SWGet_Name("Taxcode", "Tbl_Tariff", "TariffCode", TariffNo);

                                string percentage = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "taxcode", taxcode);

                                GrdDespatch.CurrentRow.Cells[24].Value = percentage;
                            }
                            else
                            {

                                GrdDespatch.CurrentRow.Cells[22].Value = "0.00";

                                GrdDespatch.CurrentRow.Cells[23].Value = Convert.ToString(GrdIssue.Rows[i].Cells[9].Value);

                                string TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "itemcode", TxtIssPartCode.Text);

                                string taxcode = SW.SWGet_Name("Taxcode", "Tbl_Tariff", "TariffCode", TariffNo);

                                string percentage = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "taxcode", taxcode);

                                GrdDespatch.CurrentRow.Cells[24].Value = percentage;
                            }
                        }


                    }



                    MainVisibleStatus("Enable");
                    GrpBox1.Visible = true;
                    GrpBox2.Visible = true;
                    GrpBox3.Visible = true;
                    GrpBoxIss.Visible = false;
                    GrdDespatch.Visible = true;

                    DTP1.Visible = true;

                    DTP3.Visible = true;
                    LblHelp1.Visible = false;
                    LblHelp2.Visible = false;
                    LblDate.Visible = false;

                    //GrdDespatch.CurrentRow.Cells[9].Value = Convert.ToDouble(GrdIssue.CurrentRow.Cells[10].Value);

                    if (CmbDcType.Text != "General")
                    {
                        GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = TxtIssPartCode.Text;
                        GrdDespatch.CurrentRow.Cells["RetitemName"].Value = TxtIssPartName.Text;
                    }
                    GrdDespatch.CurrentRow.Cells["RetQty"].Value = ExpQty.ToString();
                    GrdDespatch.CurrentRow.Cells["Qty"].Value = ExpQty.ToString();

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void BtnIssueCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpBoxIss.Visible = false;
                GrdDespatch.Visible = true;
                MainVisibleStatus("Enable");
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                DTP1.Visible = true;

                DTP3.Visible = true;
                LblHelp1.Visible = false;
                LblHelp2.Visible = false;
                LblDate.Visible = false;
                GrdIssue.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbSubDc_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSubDc.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    GrdOperation.Rows.Clear();
                    GrdIssue.Rows.Clear();
                    GrdDespatch.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CmbDcType.Text = "General";
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData5.Rows.Clear();
                        DtData6.Rows.Clear();
                        GrdOperation.Rows.Clear();
                        GrdIssue.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        CmbDcType.Enabled = true;
                        CmbDcType.Text = "General";
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssJobCardNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssPartCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssPartName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                    {

                        if (TxtSCPoNo.Text != "")
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }

                        if (CmbDcType.Text == "Project SC Rework Item")
                        {
                            if (TxtSCPoNo.Text != "")
                            {
                                Callsearch("ToolFlowProcess");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.Show(this);
                            }
                        }
                        else if (CmbDcType.Text == "General")
                        {
                            if (TxtSCPoNo.Text == "")
                            {
                            MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                            return;
                            }
                        }
                    }
                    if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                    {
                        //if (TxtSCPoNo.Text != "")
                        //{

                        if (CmbDcType.Text == "Laser")
                        {

                            Callsearch("Laser");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);

                        }
                        else
                        {
                            Callsearch("Sheet");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                        //}

                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = false;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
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

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                CmbDcType.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDesMemoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSubConCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubConCode_TextChanged(object sender, EventArgs e)
        {
            try
            {

                TxtSCPoNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbDcType_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdDespatch.Rows.Clear();
            if (CmbDcType.Text == "Shearing")
            {
                GrdDespatch.Columns["JobcardNo"].Visible = false;
                GrdDespatch.Columns["Qty"].Visible = true;
                GrdDespatch.Columns["PurchaseUom"].Visible = true;
                GrdDespatch.Columns["ConvertQty"].Visible = true;
                GrdDespatch.Columns["IssueQty"].Visible = false;
                GrdDespatch.Columns["Operation"].Visible = false;
                GrdDespatch.Columns["RetItemCode"].Visible = false;
                GrdDespatch.Columns["RetitemName"].Visible = false;
                GrdDespatch.Columns["RetQty"].Visible = false;
                GrdDespatch.Columns["Length"].Visible = true;
                GrdDespatch.Columns["Width1"].Visible = true;
                GrdDespatch.Columns["ThickNess"].Visible = true;
                GrdDespatch.Columns["ReqItem"].Visible = true;
                GrdDespatch.Columns["LayoutNo"].Visible = true;
                GrdDespatch.Columns["Weight"].Visible = true;
                GrdDespatch.Columns["Density"].Visible = true;
                GrdDespatch.Columns["Rate"].Visible = true;
                GrdDespatch.Columns["MGrnNo"].Visible = true;
                GrdDespatch.Columns["MGrnItem"].Visible = true;
                CmpStockType.Visible = true;
                label41.Visible = true;


            }


            else if (CmbDcType.Text == "Laser")
            {
                GrdDespatch.Columns["JobcardNo"].Visible = false;
                GrdDespatch.Columns["Qty"].Visible = true;
                GrdDespatch.Columns["PurchaseUom"].Visible = true;
                GrdDespatch.Columns["ConvertQty"].Visible = true;
                GrdDespatch.Columns["IssueQty"].Visible = false;
                GrdDespatch.Columns["Operation"].Visible = false;
                GrdDespatch.Columns["RetItemCode"].Visible = false;
                GrdDespatch.Columns["RetitemName"].Visible = false;
                GrdDespatch.Columns["RetQty"].Visible = false;
                GrdDespatch.Columns["Length"].Visible = true;
                GrdDespatch.Columns["Width1"].Visible = true;
                GrdDespatch.Columns["ThickNess"].Visible = true;
                GrdDespatch.Columns["ReqItem"].Visible = true;
                GrdDespatch.Columns["LayoutNo"].Visible = true;
                GrdDespatch.Columns["Weight"].Visible = true;
                GrdDespatch.Columns["Density"].Visible = true;
                GrdDespatch.Columns["Rate"].Visible = true;
                GrdDespatch.Columns["MGrnNo"].Visible = true;
                GrdDespatch.Columns["MGrnItem"].Visible = true;
                CmpStockType.Visible = true;
                label41.Visible = true;


            }
            else if (CmbDcType.Text == "Warehouse")
            {
                GrdDespatch.Columns["JobcardNo"].Visible = false;
                GrdDespatch.Columns["Qty"].Visible = true;
                GrdDespatch.Columns["PurchaseUom"].Visible = true;
                GrdDespatch.Columns["ConvertQty"].Visible = false;
                GrdDespatch.Columns["IssueQty"].Visible = false;
                GrdDespatch.Columns["Operation"].Visible = false;
                GrdDespatch.Columns["RetItemCode"].Visible = false;
                GrdDespatch.Columns["RetitemName"].Visible = false;
                GrdDespatch.Columns["RetQty"].Visible = false;
                GrdDespatch.Columns["Length"].Visible = true;
                GrdDespatch.Columns["Width1"].Visible = true;
                GrdDespatch.Columns["ThickNess"].Visible = true;
                GrdDespatch.Columns["ReqItem"].Visible = false;
                GrdDespatch.Columns["LayoutNo"].Visible = false;
                GrdDespatch.Columns["Weight"].Visible = true;
                GrdDespatch.Columns["Density"].Visible = true;
                GrdDespatch.Columns["Rate"].Visible = true;
                GrdDespatch.Columns["MGrnNo"].Visible = false;
                GrdDespatch.Columns["MGrnItem"].Visible = false;
                CmpStockType.Visible = false;
                label41.Visible = false;


            }
            else if (CmbDcType.Text == "NPD")
            {
                GrdDespatch.Columns["JobcardNo"].Visible = true;
                GrdDespatch.Columns["Qty"].Visible = false;
                GrdDespatch.Columns["PurchaseUom"].Visible = false;
                GrdDespatch.Columns["ConvertQty"].Visible = false;
                GrdDespatch.Columns["IssueQty"].Visible = true;
                GrdDespatch.Columns["Operation"].Visible = true;
                GrdDespatch.Columns["RetItemCode"].Visible = true;
                GrdDespatch.Columns["RetitemName"].Visible = true;
                GrdDespatch.Columns["RetQty"].Visible = true;
                GrdDespatch.Columns["Length"].Visible = false;
                GrdDespatch.Columns["Width1"].Visible = false;
                GrdDespatch.Columns["ThickNess"].Visible = false;
                GrdDespatch.Columns["ReqItem"].Visible = false;
                GrdDespatch.Columns["LayoutNo"].Visible = false;
                GrdDespatch.Columns["Weight"].Visible = false;
                GrdDespatch.Columns["Density"].Visible = false;
                GrdDespatch.Columns["Rate"].Visible = false;
                GrdDespatch.Columns["MGrnNo"].Visible = false;
                GrdDespatch.Columns["MGrnItem"].Visible = false;
                CmpStockType.Visible = false;
                label41.Visible = false;
            }
            else if (CmbDcType.Text == "Tool")
            {
                GrdDespatch.Columns["JobcardNo"].Visible = true;
                GrdDespatch.Columns["Qty"].Visible = false;
                GrdDespatch.Columns["PurchaseUom"].Visible = false;
                GrdDespatch.Columns["ConvertQty"].Visible = false;
                GrdDespatch.Columns["IssueQty"].Visible = true;
                GrdDespatch.Columns["Operation"].Visible = true;
                GrdDespatch.Columns["RetItemCode"].Visible = true;
                GrdDespatch.Columns["RetitemName"].Visible = true;
                GrdDespatch.Columns["RetQty"].Visible = true;
                GrdDespatch.Columns["Length"].Visible = false;
                GrdDespatch.Columns["Width1"].Visible = false;
                GrdDespatch.Columns["ThickNess"].Visible = false;
                GrdDespatch.Columns["ReqItem"].Visible = false;
                GrdDespatch.Columns["LayoutNo"].Visible = false;
                GrdDespatch.Columns["Weight"].Visible = false;
                GrdDespatch.Columns["Density"].Visible = false;
                GrdDespatch.Columns["Rate"].Visible = false;
                GrdDespatch.Columns["MGrnNo"].Visible = false;
                GrdDespatch.Columns["MGrnItem"].Visible = false;
                CmpStockType.Visible = false;
                label41.Visible = false;
            }
            else
            {
                GrdDespatch.Columns["JobcardNo"].Visible = true;
                GrdDespatch.Columns["Qty"].Visible = false;
                GrdDespatch.Columns["PurchaseUom"].Visible = false;
                GrdDespatch.Columns["ConvertQty"].Visible = false;
                GrdDespatch.Columns["IssueQty"].Visible = true;
                GrdDespatch.Columns["Operation"].Visible = true;
                GrdDespatch.Columns["RetItemCode"].Visible = true;
                GrdDespatch.Columns["RetitemName"].Visible = true;
                GrdDespatch.Columns["RetQty"].Visible = true;
                GrdDespatch.Columns["Length"].Visible = false;
                GrdDespatch.Columns["Width1"].Visible = false;
                GrdDespatch.Columns["ThickNess"].Visible = false;
                GrdDespatch.Columns["ReqItem"].Visible = false;
                GrdDespatch.Columns["LayoutNo"].Visible = false;
                GrdDespatch.Columns["Weight"].Visible = false;
                GrdDespatch.Columns["Density"].Visible = false;
                GrdDespatch.Columns["Rate"].Visible = false;
                GrdDespatch.Columns["MGrnNo"].Visible = false;
                GrdDespatch.Columns["MGrnItem"].Visible = false;
                CmpStockType.Visible = false;
                label41.Visible = false;
            }
        }

        private void ChkPendingQty()
        {
            if (GrdIssue.CurrentCell.ColumnIndex == 5 || GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[1].Value)))
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[5].Value)))
                    {
                        GrdIssue.CurrentRow.Cells[5].Value = 0;
                    }
                    if (string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[6].Value)))
                    {
                        GrdIssue.CurrentRow.Cells[6].Value = 0;
                    }
                    double POQty = Convert.ToDouble(GrdIssue.CurrentRow.Cells[5].Value);
                    double IssQty = Convert.ToDouble(GrdIssue.CurrentRow.Cells[6].Value);
                    if (IssQty > (POQty))
                    {
                        MessageBox.Show("Available JobCard Pending Qty" + POQty, SW.strCompanyName);
                        GrdIssue.CurrentRow.Cells[6].Value = "0.0";
                    }
                }
            }
        }

        private void CmbDcType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, LblHlp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSSCName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("SSCName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSSCName, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SSCName");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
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
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }

                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SSCName");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_Leave(object sender, EventArgs e)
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

        private void TxtSSCName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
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
                LblSDate.Visible = false;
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
            FillGrid();
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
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
                LblSDate.Visible = false;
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void DTP5_Validated(object sender, EventArgs e)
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCard_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSJobCard, LblHlp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCard_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = true;
        }

        private void TxtSJobCard_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private bool ChkInnerStockQty()
        {

            bool ChkInnerStockQty = true;

            DataTable DT = new DataTable();
            DT = BL.SeelctDCInnerStock("InnerChk", Convert.ToString(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + '/' + TxtAccYear.Text), CmbDcType.Text, "", TxtLocationCode.Text, DtData1, DtData1);

            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    ChkInnerStockQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkInnerStockQty = false;
                }
            }
            return ChkInnerStockQty;
        }

        private void GrdIssue_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private void ShearingStockcheck()
        {
            DataTable dt = new DataTable();
            DataTable DTMain = new DataTable();
            DataTable DBData = new DataTable();
            DataRow DRow1;
            double Qty = 0.00, MovedQty = 0.00, StkQty = 0.00;
            DTMain.Columns.Add(new DataColumn("MGRNNO", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("PndQty", typeof(double)));
            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["MGRNNO"] = GrdDespatch.Rows[i].Cells["MGrnNo"].Value;
                DRow1["ItemCode"] = GrdDespatch.Rows[i].Cells["ItemCode"].Value;
                DRow1["PndQty"] = Convert.ToDouble(GrdDespatch.Rows[i].Cells["Qty"].Value);
                DTMain.Rows.Add(DRow1);

            }


            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {

                //if (DTMain.Rows.Count > 0)
                //{
                //    DataTable Dt = new DataTable();
                //    //if (CmpStockType.Text == "InHouse")
                //    //{
                //        Dt = BL.SelectSCDc("", "CheckQty", "", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), GrdDespatch.Rows[i].Cells["MGrnNo"].Value.ToString(), GrdDespatch.Rows[i].Cells["MGrnItem"].Value.ToString(), "", "", DTMain, DtPOcheck, DtData2);
                //    //}
                //    //else
                //    //{
                //    //    Dt = BL.SelectSCDc("", "CheckQtyCustomer", "", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), GrdDespatch.Rows[i].Cells["MGrnNo"].Value.ToString(), GrdDespatch.Rows[i].Cells["MGrnItem"].Value.ToString(), "", "", DTMain, DtPOcheck, DtData2);
                //    //}
                //    //if (Dt.Rows.Count > 0)
                //    //{
                      
                //    //}
                //}
                //else
                //{
                //    StkQty = 0.00;
                //}
                  StkQty = Convert.ToDouble(GrdDespatch.Rows[i].Cells["Qty"].Value);
                if (StrAction == "Save")
                {

                    if (CmpStockType.Text == "InHouse")
                    {
                        Qty = Convert.ToDouble(SW.SWGet_SumQtyfour("Quantity", "tbl_itemstock", "Locationcode", TxtLocationCode.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), "MGRNNO", GrdDespatch.Rows[i].Cells["MGrnNo"].Value.ToString(), "Mitemcode", GrdDespatch.Rows[i].Cells["MGrnItem"].Value.ToString()));
                    }
                    else
                    {
                        Qty = Convert.ToDouble(SW.SWGet_SumQtyfour("Quantity", "Tbl_custitemstock", "Locationcode", TxtLocationCode.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), "MGRNNO", GrdDespatch.Rows[i].Cells["MGrnNo"].Value.ToString(), "Mitemcode", GrdDespatch.Rows[i].Cells["MGrnItem"].Value.ToString()));
                    }
                    if (StkQty > Qty)
                    {
                        MessageBox.Show(GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString() + " " + "Total Stock is," + Convert.ToDouble(Qty), SW.strCompanyName);
                        GrdDespatch.CurrentRow.Cells["Qty"].Value = 0.00;
                        return;
                    }
                }
                else if (StrAction == "Update")
                {
                    if (CmpStockType.Text == "InHouse")
                    {
                        Qty = Convert.ToDouble(SW.SWGet_SumQtyfour("Quantity", "tbl_itemstock", "Locationcode", TxtLocationCode.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), "MGRNNO", GrdDespatch.Rows[i].Cells["MGrnNo"].Value.ToString(), "Mitemcode", GrdDespatch.Rows[i].Cells["MGrnItem"].Value.ToString()));
                    }
                    else
                    {
                        Qty = Convert.ToDouble(SW.SWGet_SumQtyfour("Quantity", "Tbl_custitemstock", "Locationcode", TxtLocationCode.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), "MGRNNO", GrdDespatch.Rows[i].Cells["MGrnNo"].Value.ToString(), "Mitemcode", GrdDespatch.Rows[i].Cells["MGrnItem"].Value.ToString()));
                    }
                    //MovedQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("POQuantity", "Tbl_SCDcDt", "DesMemoNo", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + '/' + TxtAccYear.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString()));
                    //if (StkQty > Qty)
                    //{
                    //    MessageBox.Show(GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString() + " " + "Total Stock is," + Convert.ToDouble(Qty ), SW.strCompanyName);
                    //    GrdDespatch.CurrentRow.Cells["Qty"].Value = 0.00;
                    //    return;
                    //}

                    WeightCalNew1();
                }
            }

        }

        private void GrdDespatch_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {

        }
        private void InnerDataCheck(DataTable DataTab, String st)
        {
            try
            {

                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                }
                else if (st == "DtData6")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGrid5(DataTable DataTab, string st)
        {
            try
            {
                if (GrdDespatch.CurrentRow.Cells["ItemCode"].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                                               String a = Convert.ToString(SW.STGenAccYear().ToString());
                            String b = Convert.ToString(a.Substring(2, 3).ToString());
                            String c = Convert.ToString(a.Substring(7, 2).ToString());
                            // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                            String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                            if ((DtData5.Rows[inti]["EntryNo"].ToString() == com) && (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)) && (DtData5.Rows[inti]["LayoutNo"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells["InnerItemCode"].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerItemName"].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerUom"].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerQty"].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerLength"].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerWidth"].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerThickNess"].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerWeight"].Value = DataTab.Rows[inti]["Weight"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerType"].Value = DataTab.Rows[inti]["StockType"].ToString();
                                GrdIssueItem.Rows[intr].Cells["PONO"].Value = DataTab.Rows[inti]["PONO"].ToString();

                                intr += 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdIssueItem);
                    }
                    else if (st == "DtData6")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                                 String a = Convert.ToString(SW.STGenAccYear().ToString());
                            String b = Convert.ToString(a.Substring(2, 3).ToString());
                            String c = Convert.ToString(a.Substring(7, 2).ToString());
                            // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                            String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                            if ((DtData6.Rows[inti]["EntryNo"].ToString() == com) && (DtData6.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)) && (DtData6.Rows[inti]["LayoutNo"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value)))
                            {
                                TxtScrapCode.Text = DataTab.Rows[inti]["ScrapItemCode"].ToString();
                                TxtScrapItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtScrapCode.Text);
                                TxtScrapWeight.Text = DataTab.Rows[inti]["ScrapWeight"].ToString();
                                TxtDeviation.Text = DataTab.Rows[inti]["Deviation"].ToString();
                                intr += 1;
                            }
                        }
                    }
                    SW.SWRowHeaderNo(GrdIssueItem);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void WeightTotal()
        {
            double Weight = 0.00, Component = 0.00, CutBit = 0.00, Scrap = 0.00, Fg = 0.00;
            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
            {
                Weight += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Component")
                {
                    Component += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Cut Bit")
                {
                    CutBit += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Scrap")
                {
                    Scrap += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Finished")
                {
                    Fg += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }

            }

            if (TxtScrapWeight.Text == "")
            {
                TxtScrapWeight.Text = "0.00";
            }
            if (TxtDeviation.Text == "")
            {
                TxtDeviation.Text = "0.00";
            }

            if (TxtshearWeight.Text == "")
            {
                TxtshearWeight.Text = "0.00";
            }

            TxtTotalWeightShearing.Text = Convert.ToDouble(Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text)).ToString("0.00");
            TxtBalance.Text = Convert.ToDouble(Convert.ToDouble(TxtshearWeight.Text) - (Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text))).ToString("0.00");
          
            //new
            if (Convert.ToDouble(TxtBalance.Text)>0)
           {
            TxtScrapWeight.Text = TxtBalance.Text;
           }
            
            TxtComPonent.Text = Component.ToString();
            TxtCutBit.Text = CutBit.ToString();
            txtfgWeight.Text = Fg.ToString();
            Txtscrap.Text = Convert.ToDouble(Scrap + Convert.ToDouble(TxtScrapWeight.Text)).ToString();
            Scrap = Convert.ToDouble(Txtscrap.Text);
            if (Scrap > 0)
            {
                Txtscrapper.Text = Math.Round((Scrap / (Component + Fg + CutBit)) * 100, 2).ToString();
            }
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            } 
                
            //// Deviation  is allow to 5%///
            String DeviationTag = SW.SWGet_Name("Deviation", "Tbl_StoresSettingScreen", "1", "1");
            if (DeviationTag == "YES")
            {
                if (Convert.ToDouble(TxtComPonent.Text) > 0)
                {
                    Double abc = 0, Deviation;
                    abc = Convert.ToDouble(TxtComPonent.Text);
                    Deviation = (abc * 5) / 100;
                    TxtDeviation.Text = Convert.ToString(Deviation);
                }
                if (Convert.ToDouble(TxtCutBit.Text) > 0)
                {
                    Double abc = 0, Deviation;
                    abc = Convert.ToDouble(TxtCutBit.Text);
                    Deviation = (abc * 5) / 100;
                    TxtDeviation.Text = Convert.ToString(Deviation);
                }
            }  
        }
        private void WeightCal()
        {
            double weight = 0.00, IssQty = 0.00, Area = 0.00, Density = 0.00;

            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerType"].Value) == "Finished")
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {
                    string Item = GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString();
                    string MainItem = SW.SWGet_Name("Itemcode", "tbl_Flowprocessdt", "RetItemCode", Item);
                    DataSet Dtitem = new DataSet();
                    DataTable Dt = new DataTable();
                    Dtitem = BL.SelectSCDcDS("", "GetBomItem", "", MainItem, "", "", "", "", Dt);
                    if (Dtitem.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Dtitem.Tables[0].Rows.Count; i++)
                        {
                            string BlankItem = Dtitem.Tables[0].Rows[i]["MaterialCode"].ToString();
                            Double Weit = Convert.ToDouble(Dtitem.Tables[0].Rows[i]["WeightQty"]);
                            weight = weight + Weit;
                        }
                    }
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;



                }

            }
            else
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {

                    weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString()));
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;

                }
                else
                {
                    Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text));

                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;

                    SW.MaterialWeightCalculation(Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerLength"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value), out Area);
                    // Area = (Density * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value)) / 1000000;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area * IssQty;
                }
            }


            WeightTotal();
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            }
        }
        private void GrdIssueItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode;
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {

                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                        {
                            if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                            {
                                Callsearch("InnerItem");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.ShowDialog(this);

                            }
                            else
                            {
                                Callsearch("InnerItemFG");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                                FrmV.ShowDialog(this);

                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Type", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }

            keyCode = (int)Keys.F2;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

                SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdIssueItem.Rows.Count > 0)
                {
                    String JobCardNo, PartCode, LayoutNo;
                    PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                    LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);

                    SW.STRowDelete(GrdIssueItem);
                    InnerDataDelF25(DtData1, "", PartCode, LayoutNo);
                }
            }
            SW.SWRowHeaderNo(GrdIssueItem);
        }

        private void GrdIssueItem_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void GrdIssueItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {
                if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                        {
                            Callsearch("InnerItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            Callsearch("InnerItemFG");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.ShowDialog(this);

                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please select the Type", SW.strCompanyName);
                    return;
                }
            }
        }

        private void GrdIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 4 || GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7)
            {
                WeightCal();
            }
            WeightTotal();

        }
        private void InnerDataDelF25(DataTable DT1, String JobCardNo, String PartCode, string LayoutNo)
        {
            try
            {
              //  String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                String VntIssueNo = com;


                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData5.Rows[j - 1][1].ToString() == PartCode) && (DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdIssueItem))
                { //hide 8487
                    //WeightTotal();
                    if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                    {
                        MessageBox.Show("Weight Mismatched", SW.strCompanyName);
                        return;
                    }

                    if (Convert.ToDouble(TxtScrapWeight.Text)>0)
                    {
                        if (TxtScrapCode.Text=="")
                      {
                           MessageBox.Show("ScrapCode Should Not be Empty", SW.strCompanyName);
                           return;
                           TxtScrapCode.Focus();

                      }

                    }
                    InnerDataDel5(DtData5);
                    InnerDataDel6(DtData6);
                   // string com = TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text;

                    String a = Convert.ToString(SW.STGenAccYear().ToString());
                    String b = Convert.ToString(a.Substring(2, 3).ToString());
                    String c = Convert.ToString(a.Substring(7, 2).ToString());

                    String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                    for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                    {
                        DRow5 = DtData5.NewRow();
                        DRow5["EntryNo"] = Convert.ToString(com);
                        DRow5["ItemCode"] = GrdDespatch.CurrentRow.Cells["ItemCode"].Value;
                        DRow5["LayoutNo"] = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value;
                        DRow5["ReceivedQty"] = GrdDespatch.CurrentRow.Cells["Qty"].Value;
                        DRow5["MaterialCode"] = GrdIssueItem.Rows[i].Cells["InnerItemCode"].Value;
                        DRow5["MaterialName"] = GrdIssueItem.Rows[i].Cells["InnerItemName"].Value;
                        DRow5["UOM"] = GrdIssueItem.Rows[i].Cells["InnerUom"].Value;
                        DRow5["ReqQty"] = GrdIssueItem.Rows[i].Cells["InnerQty"].Value;
                        DRow5["Length"] = GrdIssueItem.Rows[i].Cells["InnerLength"].Value;
                        DRow5["Width"] = GrdIssueItem.Rows[i].Cells["InnerWidth"].Value;
                        DRow5["Thickness"] = GrdIssueItem.Rows[i].Cells["InnerThickNess"].Value;
                        DRow5["Weight"] = GrdIssueItem.Rows[i].Cells["InnerWeight"].Value;
                        DRow5["StockType"] = GrdIssueItem.Rows[i].Cells["InnerType"].Value;
                        DRow5["RowNo"] = Convert.ToInt16(GrdDespatch.CurrentRow.Index + 1);
                        DRow5["PONO"] = GrdIssueItem.Rows[i].Cells["PONO"].Value;
                        DRow5["SLNO"] = Convert.ToInt32(i) + 1;
                        DtData5.Rows.Add(DRow5);
                        DtAllocate5 = DtData5;
                    }

                    if (TxtScrapCode.Text != "")
                    {
                        DRow6 = DtData6.NewRow();
                        DRow6["EntryNo"] = Convert.ToString(com);
                        DRow6["ItemCode"] = GrdDespatch.CurrentRow.Cells["ItemCode"].Value;
                        DRow6["LayoutNo"] = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value;
                        DRow6["ScrapItemCode"] = TxtScrapCode.Text;
                        DRow6["ScrapWeight"] = TxtScrapWeight.Text == "" ? "0.00" : TxtScrapWeight.Text;
                        DRow6["Deviation"] = TxtDeviation.Text == "" ? "0.00" : TxtDeviation.Text;
                        DRow6["ComponentWeight"] = TxtComPonent.Text == "" ? "0.00" : TxtComPonent.Text;
                        DRow6["CutBitWeight"] = TxtCutBit.Text == "" ? "0.00" : TxtCutBit.Text;
                        DRow6["ScrapPer"] = Txtscrapper.Text == "" ? "0.00" : Txtscrapper.Text;
                        DRow6["TotalWeight"] = TxtTotalWeightShearing.Text == "" ? "0.00" : TxtTotalWeightShearing.Text;
                        DRow6["PType"] = "SC DC";
                        DRow6["MGrnNo"] = TxtMGrnNo.Text;
                        DRow6["MGrnItemcode"] = TxtMGrnitem.Text;
                        DtData6.Rows.Add(DRow6);
                        DtAllocate6 = DtData6;
                    }

                    MainVisibleStatus("Enable");

                    GrbShearing.Visible = false;
                    GrpBox1.Visible = true;
                    GrdDespatch.Visible = true;
                    GrpBox3.Visible = true;
                    GrpBoxIss.Visible = false;
                    GrpBoxOp.Visible = false;
                    GrpBox1.Visible = true;
                    GrpBox2.Visible = true;
                    GrpBox3.Visible = true;
                    // GrbShearing.SendToBack();
                    // GrbShearing.Focus();

                    TxtScrapCode.Clear();
                    TxtScrapItemName.Clear();
                    GrdIssueItem.Rows.Clear();
                    TxtScrapWeight.Text = "0.00";
                    TxtBalance.Text = "0.00";
                    TxtTotalWeightShearing.Text = "0.00";
                    TxtTotalWeightShearing.BackColor = Color.LightGray;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDel5(DataTable DT1)
        {
            try
            {
                //String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String EntryNo = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                        String LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);

                        if ((DtData5.Rows[j - 1][0].ToString() == EntryNo) && DtData5.Rows[j - 1][1].ToString() == PartCode && DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo)
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel6(DataTable DT1)
        {
            try
            {
                //String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String EntryNo = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                        String LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);

                        if ((DtData6.Rows[j - 1][0].ToString() == EntryNo) && DtData6.Rows[j - 1][1].ToString() == PartCode && DtData6.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo)
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShearingCancel_Click(object sender, EventArgs e)
        {
            MainVisibleStatus("Enable");

            GrbShearing.Visible = false;
            GrpBox1.Visible = true;
            GrdDespatch.Visible = true;
            GrpBox3.Visible = true;
            GrpBoxIss.Visible = false;
            GrpBoxOp.Visible = false;
            GrpBox1.Visible = true;
            GrpBox2.Visible = true;
            GrpBox3.Visible = true;
            GrbShearing.SendToBack();

        }

        private void TxtScrapCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScrapCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            FrmV.Show(this);
        }

        private void TxtScrapCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScrapCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtScrapCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScrapCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtScrapWeight_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (TxtScrapCode.Text != "")
            {
                SW.FlexAllowNumeric(TxtScrapWeight, e);
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtScrapWeight_Validated(object sender, EventArgs e)
        {
            if (TxtScrapWeight.Text == "" || TxtScrapWeight.Text == "." || TxtScrapWeight.Text == "0.")
            {
                TxtScrapWeight.Text = "0.00";
            }
            Txtscrap.Text = TxtScrapWeight.Text;
            WeightTotal();
        }

        private void TxtDeviation_Validated(object sender, EventArgs e)
        {
            if (TxtDeviation.Text == "" || TxtDeviation.Text == "." || TxtDeviation.Text == "0.")
            {
                TxtDeviation.Text = "0.00";
            }
            WeightTotal();
        }

        private void TxtDeviation_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtDeviation, e);
        }
        private void WeightCalNew()
        {
            double Length = 0.00, Width = 0.00, Thickness = 0.00, Density = 0.00, Qty = 0.00, Weight = 0.00;

            if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
            {
                Qty = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                Length = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Length"].Value);
                Width = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Width1"].Value);
                Thickness = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["ThickNess"].Value);
                Density = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Density"].Value);
                SW.MaterialWeightCalculation(Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value), Convert.ToDouble(Density), Convert.ToString(Length), Convert.ToString(Width), Convert.ToString(Thickness), out Weight);
                //  Weight = ((Length * Width * Thickness * Density) / 1000000) * Qty;
                GrdDespatch.CurrentRow.Cells["Weight"].Value = Weight * Qty;
            }
        }


        private void WeightCalNew1()
        {

            if (BtnSubmit.Text == "&Submit")
            {

                for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
                {

                    GrdDespatch.CurrentRow.Cells[23].Value = Convert.ToDouble(GrdDespatch.Rows[i].Cells[18].Value) * Convert.ToDouble(GrdDespatch.Rows[i].Cells[20].Value);

                    string TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "itemcode", TxtIssPartCode.Text);

                    string taxcode = SW.SWGet_Name("Taxcode", "Tbl_Tariff", "TariffCode", TariffNo);

                    string percentage = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "taxcode", taxcode);

                    GrdDespatch.CurrentRow.Cells[24].Value = percentage;

                    SubTotal();
                }
            }


            else
            {
                for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
                {

                    GrdDespatch.CurrentRow.Cells[23].Value = Convert.ToDouble(GrdDespatch.Rows[i].Cells[4].Value) * Convert.ToDouble(GrdDespatch.Rows[i].Cells[20].Value);

                    string TariffNo = SW.SWGet_Name("TariffNo", "Tbl_ItemHd", "itemcode", TxtIssPartCode.Text);

                    string taxcode = SW.SWGet_Name("Taxcode", "Tbl_Tariff", "TariffCode", TariffNo);

                    string percentage = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "taxcode", taxcode);

                    GrdDespatch.CurrentRow.Cells[24].Value = percentage;

                    SubTotal();
                }
            }
        }





        private void GrdDespatch_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
            {
                if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                {
                    ShearingStockcheck();
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                {
                    WeightCalNew();
                }

                if (GrdDespatch.CurrentCell.ColumnIndex == 20)
                {
                    WeightCalNew1();
                }


                if (GrdDespatch.CurrentCell.ColumnIndex == 8)
                {
                    string LayoutNo = "", itemcode = "";
                    LayoutNo = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value.ToString();
                    itemcode = GrdDespatch.CurrentRow.Cells["ItemCode"].Value.ToString();
                    int RowCount = GrdDespatch.CurrentCell.RowIndex;
                    int RowCount1 = GrdDespatch.Rows.Count;

                    if (RowCount1 > 1)
                    {
                        for (int i = 0; i < GrdDespatch.Rows.Count - 1; i++)
                        {
                            if (RowCount != i)
                            {
                                if (LayoutNo == Convert.ToString(GrdDespatch.Rows[i].Cells["LayoutNo"].Value) && itemcode == Convert.ToString(GrdDespatch.Rows[i].Cells["ItemCode"].Value))
                                {
                                    MessageBox.Show("This LayOut No & Item Already Exist", SW.strCompanyName);
                                    GrdDespatch.CurrentRow.Cells["LayoutNo"].Value = "";
                                    return;
                                }
                            }
                        }
                    }
                }
            }
        }

        public bool SWGridCheckReaptedRowTwo(DataGridView Grd, String strdata, String strdata1, String intcolumn0, String intcolumn1)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == intcolumn0)
                    {
                        if (strdata1 == intcolumn1)
                        {
                            retchk = false;
                            break;
                        }
                    }
                }
            }
            return retchk;
        }





        private void DisplayInnerTable(String SCGrnNo)
        {
            DtData5.Rows.Clear();
            DtData6.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectSCDcDS(SCGrnNo, "SelectShearingDt", "", "", "", "", "", "", Dtcheck);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    DRow5 = DtData5.NewRow();

                    DRow5["EntryNo"] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                    DRow5["ReceivedQty"] = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                    DRow5["MaterialCode"] = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                    DRow5["MaterialName"] = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                    DRow5["UOM"] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    DRow5["ReqQty"] = DS.Tables[0].Rows[i]["ReqQty"].ToString();
                    DRow5["Length"] = DS.Tables[0].Rows[i]["Length"].ToString();
                    DRow5["Width"] = DS.Tables[0].Rows[i]["Width"].ToString();
                    DRow5["Thickness"] = DS.Tables[0].Rows[i]["Thickness"].ToString();
                    DRow5["Weight"] = DS.Tables[0].Rows[i]["Weight"].ToString();
                    DRow5["StockType"] = DS.Tables[0].Rows[i]["StockType"].ToString();
                    DRow5["RowNo"] = DS.Tables[0].Rows[i]["RowNo"].ToString();
                    DRow5["SLNO"] = DS.Tables[0].Rows[i]["SLNO"].ToString();
                    DRow5["PONO"] = DS.Tables[0].Rows[i]["PONO"].ToString();
                    DtData5.Rows.Add(DRow5);
                }

            }

            DS = BL.SelectSCDcDS(SCGrnNo, "SelectShearingDt1", "", "", "", "", "", "", Dtcheck);
            row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    DRow5 = DtData6.NewRow();

                    DRow5["EntryNo"] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                    DRow5["ScrapItemCode"] = DS.Tables[0].Rows[i]["ScrapItemCode"].ToString();
                    DRow5["ScrapWeight"] = DS.Tables[0].Rows[i]["ScrapWeight"].ToString();
                    DRow5["Deviation"] = DS.Tables[0].Rows[i]["Deviation"].ToString();
                    DRow5["ComponentWeight"] = DS.Tables[0].Rows[i]["ComponentWeight"].ToString();
                    DRow5["CutBitWeight"] = DS.Tables[0].Rows[i]["CutBitWeight"].ToString();
                    DRow5["ScrapPer"] = DS.Tables[0].Rows[i]["ScrapPer"].ToString();
                    DRow5["TotalWeight"] = DS.Tables[0].Rows[i]["TotalWeight"].ToString();
                    DRow5["PType"] = DS.Tables[0].Rows[i]["PType"].ToString();
                    DtData6.Rows.Add(DRow5);
                }

            }
        }


        private void DisplayInnerTable1(String SCGrnNo)
        {
            DtData5.Rows.Clear();
            DtData6.Rows.Clear();
            DtData5.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData5.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData5.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData5.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData5.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Length", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Width", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Thickness", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Weight", typeof(string)));
            DtData5.Columns.Add(new DataColumn("StockType", typeof(string)));
            DtData5.Columns.Add(new DataColumn("SLNO", typeof(string)));
            DtData5.Columns.Add(new DataColumn("RowNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("PONO", typeof(string)));

            DtData6.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData6.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Deviation", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
            DtData6.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
            DtData6.Columns.Add(new DataColumn("PType", typeof(string)));

            DataSet DS = new DataSet();
            DS = BL.SelectSCDcDS(SCGrnNo, "SelectShearingDt", "", "", "", "", "", "", Dtcheck);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    DRow5 = DtData5.NewRow();

                    DRow5["EntryNo"] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                    DRow5["ReceivedQty"] = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                    DRow5["MaterialCode"] = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                    DRow5["MaterialName"] = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                    DRow5["UOM"] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    DRow5["ReqQty"] = DS.Tables[0].Rows[i]["ReqQty"].ToString();
                    DRow5["Length"] = DS.Tables[0].Rows[i]["Length"].ToString();
                    DRow5["Width"] = DS.Tables[0].Rows[i]["Width"].ToString();
                    DRow5["Thickness"] = DS.Tables[0].Rows[i]["Thickness"].ToString();
                    DRow5["Weight"] = DS.Tables[0].Rows[i]["Weight"].ToString();
                    DRow5["StockType"] = DS.Tables[0].Rows[i]["StockType"].ToString();
                    DRow5["RowNo"] = DS.Tables[0].Rows[i]["RowNo"].ToString();
                    DRow5["SLNO"] = DS.Tables[0].Rows[i]["SLNO"].ToString();
                    DRow5["PONO"] = DS.Tables[0].Rows[i]["PONO"].ToString();
                    DtData5.Rows.Add(DRow5);
                }

            }

            DS = BL.SelectSCDcDS(SCGrnNo, "SelectShearingDt1", "", "", "", "", "", "", Dtcheck);
            row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    DRow5 = DtData6.NewRow();

                    DRow5["EntryNo"] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                    DRow5["ScrapItemCode"] = DS.Tables[0].Rows[i]["ScrapItemCode"].ToString();
                    DRow5["ScrapWeight"] = DS.Tables[0].Rows[i]["ScrapWeight"].ToString();
                    DRow5["Deviation"] = DS.Tables[0].Rows[i]["Deviation"].ToString();
                    DRow5["ComponentWeight"] = DS.Tables[0].Rows[i]["ComponentWeight"].ToString();
                    DRow5["CutBitWeight"] = DS.Tables[0].Rows[i]["CutBitWeight"].ToString();
                    DRow5["ScrapPer"] = DS.Tables[0].Rows[i]["ScrapPer"].ToString();
                    DRow5["TotalWeight"] = DS.Tables[0].Rows[i]["TotalWeight"].ToString();
                    DRow5["PType"] = DS.Tables[0].Rows[i]["PType"].ToString();
                    DtData6.Rows.Add(DRow5);
                }

            }
        }
        private bool CheckInner()
        {
            bool Chk = true;
            for (int i = 0; i < GrdDespatch.Rows.Count - 1; i++)
            {
                string ItemCode = Convert.ToString(GrdDespatch.Rows[i].Cells["ItemCode"].Value);
                string LayoutNo = Convert.ToString(GrdDespatch.Rows[i].Cells["LayoutNo"].Value);
                if (DtData5.Rows.Count > 0)
                {
                    for (int j = 0; j < DtData5.Rows.Count; j++)
                    {

                                   String a = Convert.ToString(SW.STGenAccYear().ToString());
                        String b = Convert.ToString(a.Substring(2, 3).ToString());
                        String c = Convert.ToString(a.Substring(7, 2).ToString());
                        // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                        String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));

                        if ((DtData5.Rows[j]["EntryNo"].ToString() == com) && (DtData5.Rows[j]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.Rows[i].Cells["itemCode"].Value)) && (DtData5.Rows[j]["LayoutNo"].ToString() == Convert.ToString(GrdDespatch.Rows[i].Cells["LayOutNo"].Value)))
                        {
                            Chk = true;
                            // return Chk;
                        }
                        else
                        {
                            MessageBox.Show("Plese Give the Requested Item  for " + " " + GrdDespatch.Rows[i].Cells["itemCode"].Value.ToString(), SW.strCompanyName);
                            Chk = false;
                            return Chk;

                        }
                    }

                }
                else
                {
                    MessageBox.Show("Plese Give the Requested Item  for " + " " + GrdDespatch.Rows[i].Cells["itemCode"].Value.ToString(), SW.strCompanyName);
                    Chk = false;
                    return Chk;
                }
            }
            return Chk;
        }

        private void GrdIssueItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFillGrid_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdFillGrid);
        }

        private void GrdIssue_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            Decimal PndQty, Noms, IssQty, qty;

            PndQty = Convert.ToDecimal(GrdIssue.CurrentRow.Cells[5].Value);
            Noms = Convert.ToDecimal(GrdIssue.CurrentRow.Cells[3].Value);
            //IssQty =PndQty*Noms;

            IssQty = PndQty;

            qty = Convert.ToDecimal(GrdIssue.CurrentRow.Cells[6].Value);
            if (qty > IssQty)
            {
                MessageBox.Show("Issue Quantity Should not be greater than " + IssQty + "");
                GrdIssue.CurrentRow.Cells[6].Value = 0;
                return;
            }
        
        }

        private void GrpBox3_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDute_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS6, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDute_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDute_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDute.Text != "")
                {
                    if (TxtDute.Text.Length < 10)
                    {
                        SW.IsDate(TxtDute.Text);
                        TxtDute.Clear();
                        TxtDute.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("SubContractor PO Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSCPoDate.Text), "Despatch Memo Date") == false)
                        {
                            TxtDute.Text = "";
                            TxtDute.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTPDue_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDute.Text = Convert.ToDateTime(DTPDue.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrpBox1_Enter(object sender, EventArgs e)
        {

        }

        private void GrdDespatch_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (GrdDespatch.CurrentCell.ColumnIndex == 22)
            {
                groupBox4.Visible = true;
                BringToFront();

            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            groupBox4.Visible = false;
        }

        private void txtSchNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Sch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSchNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int ascii = Convert.ToInt16(e.KeyCode);
                    if (ascii == 8 || ascii == 46)
                    {
                        txtSchNo.Clear();
                        TxtSchDate.Clear();
                        TxtSCPoNo.Clear();
                        TxtSCPoDate.Clear();
                        GrdIssue.Rows.Clear();
                        GrdOperation.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        return;
                    }
                    else
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Sch");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSchNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    int ascii = Convert.ToInt16(e.KeyChar);
                    if (ascii == 8 || ascii == 46)
                    {
                        txtSchNo.Clear();
                        TxtSchDate.Clear();
                        TxtSCPoNo.Clear();
                        TxtSCPoDate.Clear();
                        GrdIssue.Rows.Clear();
                        GrdOperation.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        return;
                    }
                    else
                    {
                        Callsearch("Sch");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrbShearing_Enter(object sender, EventArgs e)
        {

        }

        private void BtnStockDetails_Click(object sender, EventArgs e)
        {
            groupBox1.Visible = true;
            c1FlexGridStockDetails.Clear();
            DataTable Dt = new DataTable();
            Dt = BL.SelectSCDc("", "StockDetails", "", "", TxtSCPoNo.Text, "", "", "", Dtcheck, DtPOcheck, DtData2);
            if (Dt.Rows.Count > 0)
            {
                c1FlexGridStockDetails.DataSource = Dt;
                c1FlexGridStockDetails.AutoSizeCols();
            }


        }

        private void button1_Click(object sender, EventArgs e)
        {
            groupBox1.Visible = false;
        }


        public void AutoComplete()
        {


            DataTable dt1 = new DataTable();
            dt1 = BL.SelectSCDc(Convert.ToString(TxtVehicleNo.Text), "AutoCompleteVehicleN", "", "", "", "", "", "", Dtcheck, DtPOcheck, DtData2);

            if (dt1.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtVehicleNo, dt1);
            }



        }

        private void GrdFillGrid_Click(object sender, EventArgs e)
        {
            AutoComplete();
        }

        private void BtnpacDet_Click(object sender, EventArgs e)
        {

        }

        private void BtnPacCancel_Click(object sender, EventArgs e)
        {


        }

        private void GrdTray1_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdTray1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdTray1, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdTray1.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Tray");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);

                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode, TrayCode;
                    JobCardNo = TxtJobcardNo.Text;
                    PartCode = TxPartNo.Text;
                    TrayCode = Convert.ToString(GrdTray1.CurrentRow.Cells[0].Value);
                    if ((GrdTray1.Rows.Count - 2) == GrdTray1.CurrentRow.Index)
                    {
                        if (!GrdTray1.CurrentRow.IsNewRow)
                        {
                            if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                GrdTray1.Rows.Remove(GrdTray1.CurrentRow);
                                InnerDataDelF2OTray(DtData7, JobCardNo, PartCode);
                            }
                            else
                            {
                                return;
                            }
                        }
                    }


                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdTray1.Rows.Insert(GrdTray1.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdTray1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTray1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdTray1.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Tray");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                        FrmV.Show(this);

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTray1_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdTray1.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Tray");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTray1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void BtnpacDet_Click_1(object sender, EventArgs e)
        {
            try
            {

                //for (int i = 0; i < GrdTray1.RowCount; i++)
                //{
                //    if (Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == null)
                //    {
                //        if (Convert.ToDouble(GrdTray1.Rows[i].Cells[2].Value) > 0.00)
                //        {
                //            MessageBox.Show("Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                //            return;
                //        }
                //    }
                //}

                //double qty = Convert.ToDouble(GrdDespatch.CurrentRow.Cells[14].Value);
                double count = 0.0;
                double a = 0.0;

                for (int i = 0; i < GrdTray1.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Tray Code should not be empty", SW.strCompanyName);
                        GrdTray1.Rows[i].Cells[2].Value = 0.00;
                        GrdTray1.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdTray1.Rows[i].Cells[2].Value);
                        a = a + count;
                        TxtTotal.Text = a.ToString();
                    }
                }

                //if (qty == a)
                //{
                    InnerDataDelTray(DtData7);
                    String RetItemCode, RetItemName;
                    int count1 = GrdTray1.RowCount;

                    for (int i = 0; i < GrdTray1.RowCount - 1; i++)
                    {
                        String com = TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text;
                        DRow7 = DtData7.NewRow();
                        DRow7["DesMemoNo"] = Convert.ToString(com);
                        DRow7["JobCardNo"] = "";
                        DRow7["ItemCode"] ="";
                        DRow7["ReturnItemCode"] = "";
                        DRow7["TrayCode"] = Convert.ToString(GrdTray1.Rows[i].Cells[0].Value);
                        DRow7["TrayName"] = Convert.ToString(GrdTray1.Rows[i].Cells[1].Value);
                        DRow7["Qty"] = Convert.ToString(GrdTray1.Rows[i].Cells[2].Value);
                        DRow7["SINO"] = Convert.ToInt32(i + 1);
                        DRow7["RowNo"] = Convert.ToInt32(GrdTray1.CurrentCell.RowIndex) + 1;
                        DtData7.Rows.Add(DRow7);
                        DtAllocate7 = DtData7;
                    }
                    MainVisibleStatus("Enable");
                    TrayDetails.Visible = false;
                //}
                //else
                //{
                //    MessageBox.Show("Total Quantity mismatch with  Quantity::" + qty, SW.strCompanyName);
                //}
            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPacCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                TrayDetails.Visible = false;
                GrdTray1.Visible = true;
                MainVisibleStatus("Enable");
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                GrpBoxOp.Visible = false;
                DTP1.Visible = true;

                DTP3.Visible = true;
                LblHelp1.Visible = false;
                LblHelp2.Visible = false;
                LblDate.Visible = false;
                GrdTray1.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public bool ValidateGrdIssue()
        {
            bool rslt = false;
            try
            {
                for (int i = 0; i < GrdIssue.RowCount - 1; i++)
                {
                    if ((Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material" && Convert.ToString(GrdIssue.Rows[i].Cells[1].Value).Substring(3, 2) == "BL") || Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
                    {
                        if (SW.SWGridValidate(GrdTray1))
                        {
                            rslt = true;
                            return rslt;
                        }
                    }
                    else
                    {
                        rslt = false;
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return rslt;
        }

        private void ChkTray_CheckedChanged(object sender, EventArgs e)
        {
          /*  if (ChkTray.Checked == true)
            {

                if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
                {
                    MainVisibleStatus("Disable");
                    TxtJobcardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["JobcardNo"].Value);
                    TxPartNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                    TxtReturnItem.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["RetItemCode"].Value);

                    int row = GrdDespatch.CurrentRow.Index + 1;
                    TrayDetails.Left = (this.Width / 2) - (TrayDetails.Width / 2);
                    TrayDetails.Top = (this.Height / 3) - (TrayDetails.Height / 3);
                    if (DtData7.Rows.Count >= 1)
                    {
                        int j = 0;
                        j = DtData7.Rows.Count;
                        if ((j > 0))
                        {
                            while ((j > 0))
                            {
                                if ((DtData7.Rows[j - 1]["JobCardNo"].ToString() == TxtJobcardNo.Text &&
                                    DtData7.Rows[j - 1]["ItemCode"].ToString() == TxPartNo.Text &&
                                    DtData7.Rows[j - 1]["RowNo"].ToString() == row.ToString()))
                                {

                                    FillInnerGridTray(DtData7, "DtData7");
                                    j -= DtData7.Rows.Count;
                                }
                                j -= 1;
                            }
                        }

                    }

                    if (DtData7.Rows.Count >= 1)
                    {
                        int j = 0;
                        j = DtData7.Rows.Count;
                        if ((j > 0))
                        {
                            while ((j > 0))
                            {
                                if ((DtData7.Rows[j - 1]["JobCardNo"].ToString() == TxtJobcardNo.Text &&
                                    DtData7.Rows[j - 1]["ItemCode"].ToString() == TxPartNo.Text
                                    ))
                                {

                                    FillInnerGridTray(DtData7, "DtData7");
                                    j -= DtData7.Rows.Count;
                                }
                                j -= 1;
                            }
                        }

                    }
                    MainVisibleStatus("Disable");
                    TrayDetails.Visible = true;
                    TrayDetails.BringToFront();
                    TxtsDc.Text = TxtDesMemoNo.Text;
                }



            }
            else
            {
                TrayDetails.Visible = false;
                TrayDetails.SendToBack();
            } */
        }

        private void LinkTray_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            MainVisibleStatus("Disable");

            if (DtData7.Rows.Count >= 1)
            {
                int j = 0;
                j = DtData7.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData7.Rows[j - 1]["JobCardNo"].ToString() == TxtJobcardNo.Text &&
                            DtData7.Rows[j - 1]["ItemCode"].ToString() == TxPartNo.Text
                            ))
                        {

                            FillInnerGridTray(DtData7, "DtData7");
                            j -= DtData7.Rows.Count;
                        }
                        j -= 1;
                    }
                }

            }
            MainVisibleStatus("Disable");
            TrayDetails.Visible = true;
            TrayDetails.BringToFront();
            TxtsDc.Text = TxtDesMemoNo.Text;
        }
        private void LoadReport()
        {
            try
            {
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                String com = TxtLocationCode.Text + "" + TxtDesMemoNo.Text + '/' + TxtAccYear.Text;
                RptOut = new ReportDocument();
                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                String reportPath = String.Format("{0}" + "Reports\\ShearingSCDC.rpt", PathNew);
                RptOut.Load(reportPath);
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();



                Tables tables = RptOut.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
                }
                RptOut.Refresh();
                RptOut.RecordSelectionFormula = ("({Tbl_SCDcHd.DesMemoNo} = '") + com + "')";
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                dt = BL.POSupplierMail("GetEmailID", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + '/' + TxtAccYear.Text, EmployeeCode);
                if (dt.Rows.Count > 0)
                {
                    FromEmail = dt.Rows[0]["Email1"].ToString();
                }
                else
                {
                    MessageBox.Show("Please Update the UserMail information");
                    return;
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Subcontractor Dc", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {

                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    //FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "Subcontractor Dc";
                    mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + com + ".pdf"));
                    if (CC != "")
                    {
                        mail.CC.Add(CC);
                    }
                    SmtpServer.Port = 587;

                    SmtpServer.EnableSsl = true;
                    client.UseDefaultCredentials = true;
                    SmtpServer.Credentials = new System.Net.NetworkCredential(UserName, Password);
                    SmtpServer.Send(mail);
                    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                }
                else
                {
                    MessageBox.Show("Please Update the Mail information", SW.strCompanyName);
                    return;
                }

                #endregion
            }
            catch (Exception ex)
            {
                MessageBox.Show("E-Mail not Send. " + ex.Message);
            }

        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommonNew SW = new SWOTCommonNew();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = true;

            }
            else
            {
                _retChk = false;
            }
            vmCon.Close();
            return _retChk;
        }
        public static string ConvertDataTableToHTMLNEW(DataTable dt, string Title = "")
        {
            string html = "<table style='border-collapse: collapse;'>";
            int i;
            //
            html += "<tr>";
            html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;text-align:center;' colspan='" + dt.Columns.Count + "'>" + Title + "</th>";
            html += "</tr>";
            //add header row
            html += "<tr>";
            for (i = 0; i < dt.Columns.Count; i++)
                html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;'>" + dt.Columns[i].ColumnName + "</th>";
            html += "</tr>";
            //add rows

            for (i = 0; i < dt.Rows.Count - 1; i++)
            {
                if ((i + 1) % 2 == 0)
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #ffffe6; '>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
                else
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
            }

            html += "<tr>";
            for (int j = 0; j < dt.Columns.Count; j++)
                html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px;background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
            html += "</tr>";

            html += "</table>";
            return html;
        }

        private void TxtSCPoNo_Validated(object sender, EventArgs e)
        {

        }
public void FillNestlingItem()
        {
            try
            {
                String RetNestingItem = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                String NestingNo = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["MGrnNo"].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectSCDcDS(RetNestingItem, "SelectNestling", NestingNo, "", "", "", "", "", Dtcheck);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdIssueItem.Rows.Add();
                        String itemcode = DS.Tables[0].Rows[i]["Name"].ToString();
                        String poAMD = SW.SWGet_NameTwo("ItemCode", "ViwSCDCPndPONO", "ItemCode", itemcode, "PONo", TxtSCPoNo.Text);
                        if (poAMD == "")
                        {
                            MessageBox.Show("This Itemcode '" + itemcode + "' Doesnot exist in purchase order");
                            return;
                        }
                        GrdIssueItem.Rows[i].Cells["InnerItemCode"].Value = DS.Tables[0].Rows[i]["Name"].ToString();
                        GrdIssueItem.Rows[i].Cells["InnerItemName"].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["Name"].ToString());
                        GrdIssueItem.Rows[i].Cells["InnerUom"].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["Name"].ToString());
                        GrdIssueItem.Rows[i].Cells["InnerQty"].Value = DS.Tables[0].Rows[i]["AmountCompleted"].ToString();
                        GrdIssueItem.Rows[i].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["Name"].ToString());
                        GrdIssueItem.Rows[i].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["Name"].ToString());
                        GrdIssueItem.Rows[i].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["Name"].ToString());
                        GrdIssueItem.Rows[i].Cells["InnerWeight"].Value = DS.Tables[0].Rows[i]["Weight"].ToString();
                        GrdIssueItem.Rows[i].Cells["InnerType"].Value = "Component";
                        GrdIssueItem.Rows[i].Cells["PONO"].Value = TxtSCPoNo.Text;
                        //GrdIssueItem.Rows[i].Cells["InnerQty"].Selected = true;
                       
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

private void CmpStockType_SelectedIndexChanged(object sender, EventArgs e)
{
    if (CmpStockType.Text == "InHouse")
    {
        label43.Visible = false;
        TxtCustomerCode.Visible = false;
        TxtCustomerName.Visible = false;
    }
    else
    {
        label43.Visible = true;
        TxtCustomerCode.Visible = true;
        TxtCustomerName.Visible = true;
    }
}

private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
{
    try
    {
        if (BtnSubmit.Text == "&Submit")
        {

            Callsearch("CustomerCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            FrmV.Show(this);


        }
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
        if (BtnSubmit.Text == "&Submit")
        {

            Callsearch("CustomerCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            FrmV.Show(this);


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
        if (BtnSubmit.Text == "&Submit")
        {

            Callsearch("CustomerCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            FrmV.Show(this);


        }
    }
    catch (Exception ex)
    {
        MessageBox.Show(ex.Message.ToString());
    }
}
private bool ChkInnerGridScrepQty(DataTable DataTab)
{
    string ItemCode, JobacardNo;
    Double Schqty = 0, SchDtQty = 0;
    bool StrFlag = true;
    try
    {
        for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
        {
            JobacardNo = Convert.ToString(GrdDespatch.Rows[i].Cells["JobcardNo"].Value);
            ItemCode = Convert.ToString(GrdDespatch.Rows[i].Cells["ItemCode"].Value);

            StrFlag = true;
            int inti = 0;
            int intj = 0;
            intj = DataTab.Rows.Count;
            SchDtQty = 0;
            int intr = 0;
            intr = 0;
            for (inti = 0; inti <= intj - 1; inti++)
            {

                String a = Convert.ToString(SW.STGenAccYear().ToString());
                String b = Convert.ToString(a.Substring(2, 3).ToString());
                String c = Convert.ToString(a.Substring(7, 2).ToString());
                // TxtAccYear.Text = Convert.ToString((b + c).ToString());

                String com = Convert.ToString(TxtDesMemoNo.Text + '/' + Convert.ToString((b + c).ToString()));


                if ((DtData2.Rows[inti]["DesmemoNo"].ToString() == com) && (DtData2.Rows[inti]["ItemCode"].ToString() == ItemCode) && (DtData2.Rows[inti]["JobcardNo"].ToString() == JobacardNo))
                {
                    intr += 1;
                    Schqty = 1;
                }
            }
            if (Schqty == 0)
                {
                    MessageBox.Show("OperationCode Should Not Be Empty in Row " + Convert.ToInt16(i + 1), SW.strCompanyName);
                    StrFlag = false;
                    goto End;
                }
            Schqty = 0;
            
        }
    }
    catch (Exception ex)
    {
        MessageBox.Show(ex.Message.ToString());
    }
End:
    return StrFlag;
}

private void TxtSCPoNo_TextChanged(object sender, EventArgs e)
{

}

private void TxtPlaceofdespatch_DoubleClick(object sender, EventArgs e)
{
    try
    {
        if (BtnSubmit.Text == "&Submit")
        {
            Callsearch("Place Of Despatch");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
            FrmV.Show(this);
        }
    }
    catch (Exception ex)
    {
        MessageBox.Show(ex.Message.ToString());
    }

}

private void TxtPlaceofdespatch_Enter(object sender, EventArgs e)
{
    try
    {
        if (BtnSubmit.Text == "&Submit")
        {
            label47.Visible = true;
        }
    }
    catch (Exception ex)
    {
        MessageBox.Show(ex.Message.ToString());
    }

}

private void TxtPlaceofdespatch_KeyDown(object sender, KeyEventArgs e)
{
    try
    {
        if (BtnSubmit.Text == "&Submit")
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Place Of Despatch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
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

private void TxtPlaceofdespatch_KeyPress(object sender, KeyPressEventArgs e)
{
    try
    {
        if (BtnSubmit.Text == "&Submit")
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Place Of Despatch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCDc");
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

private void TxtPlaceofdespatch_Leave(object sender, EventArgs e)
{
    try
    {
        if (BtnSubmit.Text == "&Submit")
        {
            label47.Visible = false;
        }
    }
    catch (Exception ex)
    {
        MessageBox.Show(ex.Message.ToString());
    }

}

private void GrdIssueItem_CellValidated(object sender, DataGridViewCellEventArgs e)
{
    if (GrdIssueItem.CurrentCell.ColumnIndex == 4 || GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7)
    {
        if (CmbDcType.Text!="Laser")
        {
          WeightCal();
        }
    }
 
    WeightTotal();
 

   

}



    }

}