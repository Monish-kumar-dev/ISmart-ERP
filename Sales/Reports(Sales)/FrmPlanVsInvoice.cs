using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Windows.Forms.DataVisualization.Charting;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmPlanVsInvoice : Form
    {
        string CurrentData = "";
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String HeadSchMonth = "", HeadGroupCode="", HeadCustomerCode = "", HeadPartCode = "";
        string OTIF = "", ASNQTY = "", ASNVAlue = "", SchQtyPer = "", SchValue = "";
        string OTIF1 = "", ASNQTY1 = "", ASNVAlue1 = "", SchQtyPer1 = "", SchValue1 = "";

        public FrmPlanVsInvoice()
        {
            InitializeComponent();
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("Marketcallsearch2", "SCHEDULESUMMARYLOCATION", "Location", MdlAuto.StrUserName, MdlAuto.StrAccYear, txtcust.Text, TxtWorkOrderNo.Text, txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                        break;

                    case "WoNo":
                        SW.SWComSearch("Marketcallsearch2", "SCHEDULESUMMARYWONO", "WoNo", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, "", txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                        break;

                    case "CustCode":
                        if (CmbType.Text == "Plan Vs Invoice")
                        {
                            SW.SWComSearch("Marketcallsearch2", "INVOICEVSPLANSUMMARYCUSTCODE", "CustCode", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, "", txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                        }
                        else if (CmbType.Text == "Delivery Performance")
                        {
                            SW.SWComSearch("Marketcallsearch2", "DELIVERYPERFORMANCECUSTCODE", "CustCode", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, "", txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                      
                        }
                        else
                        {
                            SW.SWComSearch("Marketcallsearch2", "SCHEDULESUMMARYCUSTCODE", "CustCode", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, TxtWorkOrderNo.Text, txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                        }

                            break;

                    case "PartCode":
                            if (CmbType.Text == "Plan Vs Invoice")
                            {
                                SW.SWComSearch("Marketcallsearch2", "INVOICEVSPLANSUMMARYPARTCODE", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, "", txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                            }
                            else if (CmbType.Text == "Delivery Performance")
                            {
                                SW.SWComSearch("Marketcallsearch2", "DELIVERYPERFORMANCEPARTCODE", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, "", txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                          
                            }
                            else
                            {
                                SW.SWComSearch("Marketcallsearch2", "SCHEDULESUMMARYPARTCODE", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, TxtWorkOrderNo.Text, txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                            }
                                break;

                    case "ScheduleMonth":
                                if (CmbType.Text == "Plan Vs Invoice")
                                {
                                    SW.SWComSearch("Marketcallsearch2", "DELIVERYPERFORMANCEMONTH", "ScheduleMonth", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, "", txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                                 }
                                else if (CmbType.Text == "Delivery Performance")
                                {
                                    SW.SWComSearch("Marketcallsearch2", "DELIVERYPERFORMANCEMONTH", "ScheduleMonth", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, "", txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
                             
                                }
                                else
                                {
                                    SW.SWComSearch("Marketcallsearch2", "SCHEDULESUMMARYMONTH", "ScheduleMonth", TxtLocationCode.Text, MdlAuto.StrAccYear, txtcust.Text, TxtWorkOrderNo.Text, txtPartName.Text, TxtScheduleMonth2.Text, "", "", "");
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

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;

                case "WoNo":
                    TxtWorkOrderNo.Text = FrmViewNew.listvar;                   
                    break;

                case "CustCode":
                    TxtCustCode.Text = FrmViewNew.ListSubVar;
                    txtcust.Text = FrmViewNew.listvar;
                    break;

                case "PartCode":
                    TxtPartCode.Text = FrmViewNew.ListSubVar;
                    txtPartName.Text = FrmViewNew.listvar;
                    break;

                case "ScheduleMonth":
                    TxtScheduleMonth2.Text = FrmViewNew.listvar;
                    break;

            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

        }

        private void Process(string RepType,string Level)
        {
            DataTable Data = new DataTable();
            this.GrdSummary.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            if (RepType != "")
            {
                if (HeadSchMonth == "")
                {
                    HeadSchMonth = TxtScheduleMonth2.Text;
                }

                if (HeadCustomerCode == "")
                {
                    HeadCustomerCode = txtcust.Text;
                }

                if (TxtScheduleMonth2.Text != "")
                {
                    HeadSchMonth = TxtScheduleMonth2.Text;
                }

                if (txtcust.Text != "")
                {
                    HeadCustomerCode = txtcust.Text;
                }

                if (txtPartName.Text != "")
                {
                    HeadPartCode = txtPartName.Text;
                }

                Data = BL.PlanVsInvoiceMIS(TxtLocationCode.Text, HeadSchMonth, HeadPartCode, HeadCustomerCode, RepType, MdlAuto.StrAccYear, TxtWorkOrderNo.Text, Level);
                if (CmbType.Text == "Delivery Performance" && Level == "GROUP")
                {

                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                    cc2.BackColor = Color.Yellow;

                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                    cc3.BackColor = Color.LightGreen;

                    C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                    cc4.BackColor = Color.LightBlue;

                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 2;
                    GrdSummary.Rows.Fixed = 2;
                    GrdSummary.Cols.Count = 15;
                    GrdSummary[0, 0] = "SL NO";
                    GrdSummary[1, 0] = "SL NO";
                    GrdSummary[0, 1] = "Customer Group Code";
                    GrdSummary[1, 1] = "Customer Group Code";
                    GrdSummary[0, 2] = "Customer Name";
                    GrdSummary[1, 2] = "Customer Name";
                    GrdSummary[0, 3] = "Despatch Month";
                    GrdSummary[1, 3] = "Despatch Month";
                    GrdSummary[0, 4] = "Schedule";
                    GrdSummary[1, 4] = "Qty";
                    GrdSummary[0, 5] = "Schedule";
                    GrdSummary[1, 5] = "Value";
                    GrdSummary[0, 6] = "ASN";
                    GrdSummary[1, 6] = "Qty";
                    GrdSummary[0, 7] = "ASN";
                    GrdSummary[1, 7] = "Value";
                    GrdSummary[0, 8] = "Invoice";
                    GrdSummary[1, 8] = "Qty";
                    GrdSummary[0, 9] = "Invoice";
                    GrdSummary[1, 9] = "Value";
                    GrdSummary[0, 10] = "OTIF(%)";
                    GrdSummary[1, 10] = "OTIF(%)";
                    GrdSummary[0, 11] = "Delivery Performance-ASN(%)";
                    GrdSummary[1, 11] = "Qty";
                    GrdSummary[0, 12] = "Delivery Performance-ASN(%)";
                    GrdSummary[1, 12] = "Value";
                    GrdSummary[0, 13] = "Delivery Performance-SCH(%)";
                    GrdSummary[0, 14] = "Delivery Performance-SCH(%)";
                    GrdSummary[1, 13] = "Qty";
                    GrdSummary[1, 14] = "Value";
                    double Otifsum = 0.00, count = 0.00;
                    for (int i = 0; i < Data.Rows.Count; i++)
                    {
                        GrdSummary.Rows.Add();
                        GrdSummary[i + 2, 1] = Data.Rows[i]["CustomerCode"];
                        GrdSummary[i + 2, 2] = Data.Rows[i]["CustomerGroupName"];
                        GrdSummary[i + 2, 3] = Data.Rows[i]["DespatchMonth"];
                        GrdSummary[i + 2, 4] = Data.Rows[i]["ScheduleQty"];
                        GrdSummary[i + 2, 5] = Data.Rows[i]["ScheduleValue"];
                        GrdSummary[i + 2, 6] = Data.Rows[i]["ASNQuantity"];
                        GrdSummary[i + 2, 7] = Data.Rows[i]["ASNValue"];
                        GrdSummary[i + 2, 8] = Data.Rows[i]["InvoiceQty"];
                        GrdSummary[i + 2, 9] = Data.Rows[i]["InvoiceValue"];
                        GrdSummary[i + 2, 10] = Data.Rows[i]["OTIF"];
                        Otifsum += Convert.ToDouble(Data.Rows[i]["OTIF"]);

                        if (Convert.ToDouble(Data.Rows[i]["OTIF"]) > 0)
                        {
                            count += 1;
                        }

                        GrdSummary[i + 2, 11] = Data.Rows[i]["DelPerASNQty"];
                        GrdSummary[i + 2, 12] = Data.Rows[i]["DelPerASNVal"];
                        GrdSummary[i + 2, 13] = Data.Rows[i]["DelPerSch"];
                        GrdSummary[i + 2, 14] = Data.Rows[i]["DelPerSchVal"];
                        //if (Convert.ToDouble(GrdSummary[i + 2, 8]) == 0)
                        //{
                        //    this.GrdSummary.Rows[i+2].Style = this.GrdSummary.Styles["ColumnColor"];
                        //}

                    }


                    this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor6"];

                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                    GrdSummary.Rows[0].AllowMerging = true;
                    GrdSummary.Rows[1].AllowMerging = true;
                    GrdSummary.Cols[0].AllowMerging = true;
                    GrdSummary.Cols[1].AllowMerging = true;
                    GrdSummary.Cols[2].AllowMerging = true;
                    GrdSummary.Cols[3].AllowMerging = true;
                    GrdSummary.Cols[4].AllowMerging = true;
                    GrdSummary.Cols[5].AllowMerging = true;
                    GrdSummary.Cols[6].AllowMerging = true;
                    GrdSummary.Cols[7].AllowMerging = true;
                    GrdSummary.Cols[8].AllowMerging = true;
                    GrdSummary.Cols[9].AllowMerging = true;
                    GrdSummary.Cols[10].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[11].AllowMerging = true;
                    GrdSummary.Cols[12].AllowMerging = true;
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.Pink;
                    cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];
                    Data = BL.PlanVsInvoiceMIS(TxtLocationCode.Text, HeadSchMonth, HeadPartCode, HeadCustomerCode, "OTIFOverAllGroup", MdlAuto.StrAccYear, TxtWorkOrderNo.Text, Level);
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][10] = Data.Rows[0]["OTIF"];             


                    SWRowHeaderNoComp1(GrdSummary);
                    GrdSummary.AutoSizeCols();
                }              
                else if (CmbType.Text == "Delivery Performance" && Level == "Month")
                {


                    //C1.Win.C1FlexGrid.CellStyle cc = this.GrdSummary.Styles.Add("ColumnColor");
                    //cc.BackColor = Color.IndianRed;

                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                    cc2.BackColor = Color.Yellow;

                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                    cc3.BackColor = Color.LightGreen;

                    C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                    cc4.BackColor = Color.LightBlue;

                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 2;
                    GrdSummary.Rows.Fixed = 2;
                    GrdSummary.Cols.Count = 15;
                    GrdSummary[0, 0] = "SL NO";
                    GrdSummary[1, 0] = "SL NO";
                    GrdSummary[0, 1] = "Customer Code";
                    GrdSummary[1, 1] = "Customer Code";
                    GrdSummary[0, 2] = "Customer Name";
                    GrdSummary[1, 2] = "Customer Name";
                    GrdSummary[0, 3] = "Despatch Month";
                    GrdSummary[1, 3] = "Despatch Month";
                    GrdSummary[0, 4] = "Schedule";
                    GrdSummary[1, 4] = "Qty";
                    GrdSummary[0, 5] = "Schedule";
                    GrdSummary[1, 5] = "Value";
                    GrdSummary[0, 6] = "ASN";
                    GrdSummary[1, 6] = "Qty";
                    GrdSummary[0, 7] = "ASN";
                    GrdSummary[1, 7] = "Value";
                    GrdSummary[0, 8] = "Invoice";
                    GrdSummary[1, 8] = "Qty";
                    GrdSummary[0, 9] = "Invoice";
                    GrdSummary[1, 9] = "Value";
                    GrdSummary[0, 10] = "OTIF(%)";
                    GrdSummary[1, 10] = "OTIF(%)";
                    GrdSummary[0, 11] = "Delivery Performance-ASN(%)";
                    GrdSummary[1, 11] = "Qty";
                    GrdSummary[0, 12] = "Delivery Performance-ASN(%)";
                    GrdSummary[1, 12] = "Value";
                    GrdSummary[0, 13] = "Delivery Performance-SCH(%)";
                    GrdSummary[0, 14] = "Delivery Performance-SCH(%)";
                    GrdSummary[1, 13] = "Qty";
                    GrdSummary[1, 14] = "Value";

                    for (int i = 0; i < Data.Rows.Count; i++)
                    {
                        GrdSummary.Rows.Add();
                        GrdSummary[i + 2, 1] = Data.Rows[i]["Customercode"];
                        GrdSummary[i + 2, 2] = Data.Rows[i]["CustomerName"];
                        GrdSummary[i + 2, 3] = Data.Rows[i]["DespatchMonth"];
                        GrdSummary[i + 2, 4] = Data.Rows[i]["ScheduleQty"];
                        GrdSummary[i + 2, 5] = Data.Rows[i]["ScheduleValue"];
                        GrdSummary[i + 2, 6] = Data.Rows[i]["ASNQuantity"];
                        GrdSummary[i + 2, 7] = Data.Rows[i]["ASNValue"];
                        GrdSummary[i + 2, 8] = Data.Rows[i]["InvoiceQty"];
                        GrdSummary[i + 2, 9] = Data.Rows[i]["InvoiceValue"];
                        GrdSummary[i + 2, 10] = Data.Rows[i]["OTIF"];
                     

                        GrdSummary[i + 2, 11] = Data.Rows[i]["DelPerASNQty"];
                        GrdSummary[i + 2, 12] = Data.Rows[i]["DelPerASNVal"];
                        GrdSummary[i + 2, 13] = Data.Rows[i]["DelPerSch"];
                        GrdSummary[i + 2, 14] = Data.Rows[i]["DelPerSchVal"];
                        //if (Convert.ToDouble(GrdSummary[i + 2, 8]) == 0)
                        //{
                        //    this.GrdSummary.Rows[i+2].Style = this.GrdSummary.Styles["ColumnColor"];
                        //}

                    }


                    this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor6"];

                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                    GrdSummary.Rows[0].AllowMerging = true;
                    GrdSummary.Rows[1].AllowMerging = true;
                    GrdSummary.Cols[0].AllowMerging = true;
                    GrdSummary.Cols[1].AllowMerging = true;
                    GrdSummary.Cols[2].AllowMerging = true;
                    GrdSummary.Cols[3].AllowMerging = true;
                    GrdSummary.Cols[4].AllowMerging = true;
                    GrdSummary.Cols[5].AllowMerging = true;
                    GrdSummary.Cols[6].AllowMerging = true;
                    GrdSummary.Cols[7].AllowMerging = true;
                    GrdSummary.Cols[8].AllowMerging = true;
                    GrdSummary.Cols[9].AllowMerging = true;
                    GrdSummary.Cols[10].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[11].AllowMerging = true;
                    GrdSummary.Cols[12].AllowMerging = true;
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.Pink;
                    cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];

                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][10] = OTIF;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][11] = ASNQTY;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][12] = ASNVAlue;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][13] = SchQtyPer;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][14] = SchValue;

                    SWRowHeaderNoComp1(GrdSummary);
                    GrdSummary.AutoSizeCols();
                }
                else if (CmbType.Text == "Delivery Performance" && Level == "Item")
                {
                     
                    //C1.Win.C1FlexGrid.CellStyle cc = this.GrdSummary.Styles.Add("ColumnColor");
                    //cc.BackColor = Color.IndianRed;

                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                    cc2.BackColor = Color.Yellow;

                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                    cc3.BackColor = Color.LightGreen;

                    C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                    cc4.BackColor = Color.LightBlue;

                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 2;
                    GrdSummary.Rows.Fixed = 2;
                    GrdSummary.Cols.Count = 18;
                    GrdSummary[0, 0] = "SL NO";
                    GrdSummary[1, 0] = "SL NO";
                    GrdSummary[0, 1] = "Customer Code";
                    GrdSummary[1, 1] = "Customer Code";
                    GrdSummary[0, 2] = "Customer Name";
                    GrdSummary[1, 2] = "Customer Name";
                    GrdSummary[0, 3] = "Despatch Month";
                    GrdSummary[1, 3] = "Despatch Month";

                    GrdSummary[0, 4] = "Part No";
                    GrdSummary[1, 4] = "Part No";
                    GrdSummary[0, 5] = "Part Name";
                    GrdSummary[1, 5] = "Part Name";
                    GrdSummary[0, 6] = "CustomerPartNo";
                    GrdSummary[1, 6] = "CustomerPartNo";

                    GrdSummary[0, 7] = "Schedule";
                    GrdSummary[1, 7] = "Qty";
                    GrdSummary[0, 8] = "Schedule";
                    GrdSummary[1, 8] = "Value";
                    GrdSummary[0, 9] = "ASN";
                    GrdSummary[1, 9] = "Qty";
                    GrdSummary[0, 10] = "ASN";
                    GrdSummary[1, 10] = "Value";
                    GrdSummary[0, 11] = "Invoice";
                    GrdSummary[1, 11] = "Qty";
                    GrdSummary[0, 12] = "Invoice";
                    GrdSummary[1, 12] = "Value";
                    GrdSummary[0, 13] = "OTIF(%)";
                    GrdSummary[1, 13] = "OTIF(%)";
                    GrdSummary[0, 14] = "Delivery Performance-ASN(%)";
                    GrdSummary[1, 14] = "Qty";
                    GrdSummary[0, 15] = "Delivery Performance-ASN(%)";
                    GrdSummary[1, 15] = "Value";
                    GrdSummary[0, 16] = "Delivery Performance-SCH(%)";
                    GrdSummary[0, 17] = "Delivery Performance-SCH(%)";
                    GrdSummary[1, 16] = "Qty";
                    GrdSummary[1, 17] = "Value";

                    for (int i = 0; i < Data.Rows.Count; i++)
                    {
                        GrdSummary.Rows.Add();
                        GrdSummary[i + 2, 1] = Data.Rows[i]["Customercode"];
                        GrdSummary[i + 2, 2] = Data.Rows[i]["CustomerName"];
                        GrdSummary[i + 2, 3] = Data.Rows[i]["DespatchMonth"];

                        GrdSummary[i + 2, 4] = Data.Rows[i]["PartNo"];
                        GrdSummary[i + 2, 5] = Data.Rows[i]["PartName"];
                        GrdSummary[i + 2, 6] = Data.Rows[i]["CustomerPartNo"];

                        GrdSummary[i + 2, 7] = Data.Rows[i]["ScheduleQty"];
                        GrdSummary[i + 2, 8] = Data.Rows[i]["ScheduleValue"];
                        GrdSummary[i + 2, 9] = Data.Rows[i]["ASNQuantity"];
                        GrdSummary[i + 2, 10] = Data.Rows[i]["ASNValue"];
                        GrdSummary[i + 2, 11] = Data.Rows[i]["InvoiceQty"];
                        GrdSummary[i + 2, 12] = Data.Rows[i]["InvoiceValue"];
                        GrdSummary[i + 2, 13] = Data.Rows[i]["OTIF"];
                        GrdSummary[i + 2, 14] = Data.Rows[i]["DelPerASNQty"];
                        GrdSummary[i + 2, 15] = Data.Rows[i]["DelPerASNVal"];
                        GrdSummary[i + 2, 16] = Data.Rows[i]["DelPerSch"];
                        GrdSummary[i + 2, 17] = Data.Rows[i]["ScHVal"];
                        //if (Convert.ToDouble(GrdSummary[i + 2, 11]) == 0)
                        //{
                        //    this.GrdSummary.Rows[i+2].Style = this.GrdSummary.Styles["ColumnColor"];
                        //}

                    }

                    this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor6"];

                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                    GrdSummary.Rows[0].AllowMerging = true;
                    GrdSummary.Rows[1].AllowMerging = true;
                    GrdSummary.Cols[0].AllowMerging = true;
                    GrdSummary.Cols[1].AllowMerging = true;
                    GrdSummary.Cols[2].AllowMerging = true;
                    GrdSummary.Cols[3].AllowMerging = true;
                    GrdSummary.Cols[4].AllowMerging = true;
                    GrdSummary.Cols[5].AllowMerging = true;
                    GrdSummary.Cols[6].AllowMerging = true;
                    GrdSummary.Cols[7].AllowMerging = true;
                    GrdSummary.Cols[8].AllowMerging = true;
                    GrdSummary.Cols[9].AllowMerging = true;
                    GrdSummary.Cols[10].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[11].AllowMerging = true;
                    GrdSummary.Cols[12].AllowMerging = true;
                    GrdSummary.Cols[15].AllowMerging = true;
                    GrdSummary.Cols[16].AllowMerging = true;
                    GrdSummary.Cols[17].AllowMerging = true;

                   // Data = BL.PlanVsInvoiceMIS(TxtLocationCode.Text, HeadSchMonth, HeadPartCode, HeadCustomerCode, "OTIF", MdlAuto.StrAccYear, TxtWorkOrderNo.Text, Level);

                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.Pink;
                    cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];

                    //if (Data.Rows.Count > 0)
                    //{
                    //    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][13] = Data.Rows[0]["OTIF"];
                    //}

                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][13] = OTIF1;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][14] = ASNQTY1;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][15] = ASNVAlue1;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][16] = SchQtyPer1;
                    this.GrdSummary.Rows[GrdSummary.Rows.Count - 1][17] = SchValue1;

                    SWRowHeaderNoComp1(GrdSummary);
                    GrdSummary.AutoSizeCols();
                }
                else if (CmbType.Text == "Delivery Performance" && Level == "Date")
                {
                    DataTable Date = new DataTable();
                    int monthInDigit = 4;
                    if (HeadSchMonth.Length == 3)
                    {
                        monthInDigit = DateTime.ParseExact(HeadSchMonth, "MMM", CultureInfo.InvariantCulture).Month;
                    }
                    //  Date = BL.SelectOTCalculation(TxtLocationCode.Text, "01/" + monthInDigit + "/2015", DateTime.DaysInMonth(2015, monthInDigit) + "/" + monthInDigit + "/2015", "BetweenDates");
                    var ResultsDate = from row in Data.AsEnumerable()
                                      where ((row.Field<string>("despatchmonth") != HeadSchMonth))
                                      select row;
                    if (ResultsDate.Any())
                    {
                        Date = ResultsDate.CopyToDataTable();
                    }
                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Fixed = 1;
                    GrdSummary.Rows.Count = 1;
                    //  GrdSummary.Cols.Count = 7 + (Date.Rows.Count * 2);
                    GrdSummary.Cols.Count = 12;
                    GrdSummary[0, 1] = "Customer Code";
                    GrdSummary[0, 2] = "Customer Name";
                    GrdSummary[0, 3] = "Despatch Month";
                    GrdSummary[0, 4] = "Part No";
                    GrdSummary[0, 5] = "Customer Part No";
                    GrdSummary[0, 6] = "Part Name";
                    GrdSummary[0, 7] = "Plan Date";
                    GrdSummary[0, 8] = "ASN Qty";
                    GrdSummary[0, 9] = "Invoice Qty";
                    GrdSummary[0, 10] = "OTIF(%)";
                    GrdSummary[0, 11] = "Delivery Performance-ASN(%)";

                    int j = 0;
                    DataTable FinalData = new DataTable();
                    //for (int i = 0; i < Date.Rows.Count; i++)
                    //{
                    //    GrdSummary[0, 7 + j] = Convert.ToDateTime(Date.Rows[i]["plandate"]).ToString("dd/MM/yyyy");
                    //    GrdSummary[0, 7 + j + 1] = Convert.ToDateTime(Date.Rows[i]["plandate"]).ToString("dd/MM/yyyy");
                    //    GrdSummary[1, 7 + j] = "Plan Qty";
                    //    GrdSummary[1, 7 + j + 1] = "OTIP";
                    //    var Results = from row in Data.AsEnumerable()
                    //                  where ((row.Field<string>("plandate") == Convert.ToString(GrdSummary[0, 7 + j])))
                    //                  select row;
                    //    if (Results.Any())
                    //    {
                    //        FinalData = Results.CopyToDataTable();
                    //        GrdSummary[2, 7 + j] = FinalData.Rows[0]["PlanQty"];
                    //        GrdSummary[2, 7 + j + 1] = FinalData.Rows[0]["OTIF"];
                    //    }
                    //    else
                    //    {
                    //        GrdSummary[2, 7 + j] = "0.00";
                    //        GrdSummary[2, 7 + j + 1] = "0.00";
                    //    }

                    //    j += 2;

                    //}

                    var Results = from row in Data.AsEnumerable()
                                  where ((row.Field<string>("despatchmonth") != HeadSchMonth))
                                  select row;
                    if (Results.Any())
                    {
                        FinalData = Results.CopyToDataTable();
                    }
                    for (int i = 0; i < FinalData.Rows.Count; i++)
                    {
                        GrdSummary.Rows.Add();
                        GrdSummary[i + 1, 7] = FinalData.Rows[i]["plandate"];
                        GrdSummary[i + 1, 8] = FinalData.Rows[i]["PlanQty"];
                        GrdSummary[i + 1, 9] = FinalData.Rows[i]["InvoiceQty"];
                        GrdSummary[i + 1, 10] = FinalData.Rows[i]["OTIF"];
                        GrdSummary[i + 1, 11] = FinalData.Rows[i]["DeliveryPerformance"];
                    }
                    var Results1 = from row in Data.AsEnumerable()
                                   where ((row.Field<string>("despatchmonth") == HeadSchMonth))
                                   select row;
                    if (Results1.Any())
                    {
                        FinalData = Results1.CopyToDataTable();
                        GrdSummary[1, 1] = FinalData.Rows[0]["customercode"];
                        GrdSummary[1, 2] = FinalData.Rows[0]["customername"];
                        GrdSummary[1, 3] = FinalData.Rows[0]["despatchmonth"];
                        GrdSummary[1, 4] = FinalData.Rows[0]["partno"];
                        GrdSummary[1, 5] = FinalData.Rows[0]["CustomerPartNo"];
                        GrdSummary[1, 6] = FinalData.Rows[0]["ItemName"];
                        GrdSummary.Rows.Add();
                        GrdSummary[GrdSummary.Rows.Count - 1, 8] = FinalData.Rows[0]["PlanQty"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 9] = FinalData.Rows[0]["InvoiceQty"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 10] = FinalData.Rows[0]["OTIF"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 11] = FinalData.Rows[0]["DeliveryPerformance"];
                        C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                        cc1.BackColor = Color.Pink;
                        cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                        this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];
                    }
                    if (Data.Rows.Count > 0)
                    {
                        GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                        GrdSummary.Rows[0].AllowMerging = true;
                        GrdSummary.Rows[1].AllowMerging = true;
                        GrdSummary.Cols[1].AllowMerging = true;
                        GrdSummary.Cols[2].AllowMerging = true;
                        GrdSummary.Cols[3].AllowMerging = true;
                        GrdSummary.Cols[4].AllowMerging = true;
                        GrdSummary.Cols[5].AllowMerging = true;
                       GrdSummary.Cols[6].AllowMerging = true;

                    }

                    GrdSummary.AutoSizeCols();
                }
                else
                {
                    if (Data.Rows.Count > 0)
                    {
                        GrdSummary.Rows.Fixed = 1;
                        GrdSummary.DataSource = Data;
                       
                        C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                        cc1.BackColor = Color.Pink;
                        cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                        this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];
                        SW.SWRowHeaderNoComp(GrdSummary);
                        GrdSummary.AutoSizeCols();
                    }
                    else
                    {
                        GrdSummary.DataSource = null;
                    }
                }
            }
            else
            {
                MessageBox.Show("Type should not be empty", SW.strCompanyName);
                return;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
        }

        private void button2_Click(object sender, EventArgs e)
        {
           
        }

        private void FrmPlanVsInvoice_Load(object sender, EventArgs e)
        {

            CmbType.Text = "Plan Vs Invoice";
           // TxtLocationCode.Text = "LO001";
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            TxtScheduleMonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);

        
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
            FrmV.Show(this);
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtScheduleNo_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("CustCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtcust.Clear();
                    TxtCustCode.Clear();
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtWorkOrderNo_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("WoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtWorkOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtWorkOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtWorkOrderNo.Clear();
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("PartCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtPartCode.Clear();
                    txtPartName.Clear();
                }

            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleMonth_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("ScheduleMonth");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleMonth_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScheduleMonth");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ScheduleMonth");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            HeadSchMonth = "";
            HeadCustomerCode = "";
            HeadPartCode = "";
            if (CmbType.Text == "Summary")
            {
                TxtCustCode.Visible = true;
                TxtWorkOrderNo.Visible = true;
                TxtPartCode.Visible = true;
                LblItem.Visible = true;
                label1.Visible = true;
                label4.Visible = true;

            }
            else if (CmbType.Text == "Schedule  Vs Invoice")
            {
                TxtCustCode.Visible = false;
                TxtWorkOrderNo.Visible = false;
                TxtPartCode.Visible = false;
                LblItem.Visible = false;
                label1.Visible = false;
                label4.Visible = false;
            }
            else if (CmbType.Text == "Delivery Performance")
            {
                LblItem.Visible = true;
                label1.Visible = false;
                label4.Visible = true;
                TxtCustCode.Visible = true;
                TxtWorkOrderNo.Visible = false;
                TxtPartCode.Visible = true;
            }
            else if (CmbType.Text == "Plan Vs Invoice")
            {
                            
                LblItem.Visible = true;
                label1.Visible = false;
                label4.Visible = true;
                TxtCustCode.Visible = true;
                TxtWorkOrderNo.Visible = false;
                TxtPartCode.Visible = true;
            }
        }

        private void GrdSummary_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdSummary.RowSel > 0)
            {
                if (CmbType.Text == "Schedule MIS Report" || CmbType.Text == "Plan Vs Invoice")
                {
                    int Row = GrdSummary.RowSel;
                    if ((int)e.KeyCode == (int)Keys.Enter)
                    {
                        if (CurrentData == "Customer")
                        {
                            CurrentData = "Month";
                            HeadCustomerCode = Convert.ToString(GrdSummary[Row, 1]);
                            Process(CmbType.Text, CurrentData);
                        }
                        else if (CurrentData == "Month")
                        {
                            CurrentData = "Item";
                            HeadCustomerCode = Convert.ToString(GrdSummary[Row, 1]);
                            HeadSchMonth = Convert.ToString(GrdSummary[Row, 3]);
                            Process(CmbType.Text, CurrentData);
                        }
                    }
                    else if ((int)e.KeyCode == (int)Keys.Back)
                    {
                        if (CurrentData == "Month")
                        {
                            CurrentData = "Customer";
                            HeadSchMonth = "";
                            HeadCustomerCode = "";
                            Process(CmbType.Text, CurrentData);
                        }
                        else if (CurrentData == "Item")
                        {
                            CurrentData = "Month";
                            HeadSchMonth = "";
                            Process(CmbType.Text, CurrentData);
                        }
                    }
                }
                else if (CmbType.Text == "Delivery Performance")
                {
                     int Row = GrdSummary.RowSel;
                     if ((int)e.KeyCode == (int)Keys.Enter)
                     {
                         
                         if (CurrentData == "GROUP")
                         {
                             CurrentData = "Month";
                             if (Convert.ToString(GrdSummary[Row, 1]).ToString().Length == 5)
                             {
                                 HeadGroupCode = Convert.ToString(GrdSummary[Row, 1]);
                             }
                             else 
                             {
                                 HeadGroupCode = "";
                                 CurrentData = "Item";
                             }
                             OTIF = Convert.ToString(GrdSummary[GrdSummary.RowSel, 10]);
                             ASNQTY = Convert.ToString(GrdSummary[GrdSummary.RowSel, 11]);
                             ASNVAlue = Convert.ToString(GrdSummary[GrdSummary.RowSel, 12]);
                             SchQtyPer = Convert.ToString(GrdSummary[GrdSummary.RowSel, 13]);
                             SchValue = Convert.ToString(GrdSummary[GrdSummary.RowSel, 14]);
                             OTIF1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 10]);
                             ASNQTY1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 11]);
                             ASNVAlue1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 12]);
                             SchQtyPer1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 13]);
                             SchValue1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 14]);

                             HeadCustomerCode = Convert.ToString(GrdSummary[Row, 1]);
                             HeadSchMonth = Convert.ToString(GrdSummary[Row, 3]);
                             Process(CmbType.Text, CurrentData);
                         }
                         else if (CurrentData == "Month")
                         {
                             CurrentData = "Item";
                             OTIF1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 10]);
                             ASNQTY1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 11]);
                             ASNVAlue1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 12]);
                             SchQtyPer1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 13]);
                             SchValue1 = Convert.ToString(GrdSummary[GrdSummary.RowSel, 14]);
                             HeadCustomerCode = Convert.ToString(GrdSummary[Row, 1]);
                             HeadSchMonth = Convert.ToString(GrdSummary[Row, 3]);                          
                             Process(CmbType.Text, CurrentData);
                         }
                         else if (CurrentData == "Item" && Convert.ToDouble(GrdSummary[GrdSummary.RowSel, 9])>0)
                         {
                             CurrentData = "Date";
                             HeadCustomerCode = Convert.ToString(GrdSummary[Row, 1]);
                             HeadSchMonth = Convert.ToString(GrdSummary[Row, 3]);
                             HeadPartCode = Convert.ToString(GrdSummary[Row, 4]);
                             Process(CmbType.Text, CurrentData);
                         }
                     }
                     else if ((int)e.KeyCode == (int)Keys.Back)
                     {
                         if (CurrentData == "Month")
                         {
                             CurrentData = "GROUP";
                             HeadSchMonth = "";
                             HeadCustomerCode = "" ;
                             HeadPartCode = "";
                             Process(CmbType.Text, CurrentData);
                         }
                         else if (CurrentData == "Item")
                         {
                             
                             if (HeadGroupCode.ToString().Length == 5)
                             {
                                 CurrentData = "Month";
                                 HeadCustomerCode = HeadGroupCode;
                             }
                             else
                             {
                                 HeadCustomerCode = "";
                                 HeadSchMonth = ""; 
                                 CurrentData = "GROUP";                               
                             }

                            
                             HeadPartCode = "";
                             Process(CmbType.Text, CurrentData);
                         }
                         else if (CurrentData == "Date")
                         {
                             CurrentData = "Item";
                             HeadCustomerCode = Convert.ToString(GrdSummary[1, 1]);
                             HeadSchMonth = Convert.ToString(GrdSummary[1, 3]);
                             HeadPartCode = "";
                             Process(CmbType.Text, CurrentData);
                         }
                     }
                }
            }
        }
        public void SWRowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 1; y < GV.Rows.Count - 1; y++)
                {
                    GV[y + 1, 0] = "" + Convert.ToString(y) + "";
                }
            }
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtScheduleMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtScheduleMonth2.Text = TxtScheduleMonth.Text;
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {

            TxtScheduleMonth2.Text = TxtScheduleMonth.Text;
            CmbType.Text = "Plan Vs Invoice";

            if (TxtLocationCode.Text != "")
            {

                string RepType = "";
                if (CmbType.Text == "Summary" || CmbType.Text == "Schedule MIS Report")
                {
                    if (CmbType.Text == "Summary")
                    {
                        RepType = "Summary";
                    }
                    else if (CmbType.Text == "Schedule MIS Report")
                    {
                        RepType = "Schedule MIS Report";
                    }



                    LblItem.Visible = true;
                    label1.Visible = true;
                    label4.Visible = true;
                    TxtCustCode.Visible = true;
                    TxtWorkOrderNo.Visible = true;
                    TxtPartCode.Visible = true;

                }
                else if (CmbType.Text == "Plan Vs Invoice")
                {
                    if (TxtScheduleMonth2.Text == "")
                    {
                        MessageBox.Show("Month Name should not be empty", SW.strCompanyName);
                        return;
                    }

                    RepType = "Plan Vs Invoice";
                    LblItem.Visible = true;
                    label1.Visible = false;
                    label4.Visible = true;
                    TxtCustCode.Visible = true;
                    TxtWorkOrderNo.Visible = false;
                    TxtPartCode.Visible = true;
                }
                else if (CmbType.Text == "Schedule  Vs Invoice")
                {
                    if (TxtScheduleMonth2.Text == "")
                    {
                        MessageBox.Show("Month Name should not be empty", SW.strCompanyName);
                        return;
                    }


                    RepType = "Schedule  Vs Invoice";
                    LblItem.Visible = false;
                    label1.Visible = false;
                    label4.Visible = false;
                    TxtCustCode.Visible = false;
                    TxtWorkOrderNo.Visible = false;
                    TxtPartCode.Visible = false;
                }
                else if (CmbType.Text == "Delivery Performance")
                {
                    HeadGroupCode = "";
                    RepType = "Delivery Performance";
                    LblItem.Visible = true;
                    label1.Visible = false;
                    label4.Visible = true;
                    TxtCustCode.Visible = true;
                    TxtWorkOrderNo.Visible = false;
                    TxtPartCode.Visible = true;
                }
                if (CmbType.Text == "Delivery Performance")
                {
                    CurrentData = "GROUP";
                    //CurrentData = "Month";
                }
                else
                {
                    CurrentData = "Customer";
                }
                HeadSchMonth = HeadCustomerCode = HeadPartCode = "";
                Process(RepType, CurrentData);

            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtWorkOrderNo.Clear();
            TxtCustCode.Clear();
            txtcust.Clear();
            TxtScheduleMonth2.Clear();
            TxtPartCode.Clear();
            HeadSchMonth = "";
            HeadCustomerCode = "";
            HeadPartCode = "";
            GrdSummary.DataSource = null;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            TxtScheduleMonth.SelectedIndex = Convert.ToInt16(S) - 1;

            CmbType.Text = "Plan Vs Invoice";
           // TxtLocationCode.Text = "LO001";
            TxtScheduleMonth2.Text = TxtScheduleMonth.Text;
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void TxtLocName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanVsInvoice");
            FrmV.Show(this);
        }
    }
}
