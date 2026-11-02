using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmCNCProductionEntryNew : Form
    {
        // SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, ShortName, TmpInc;
        int _intIncNo;

        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtData7 = new DataTable();
        DataRow DRow1, DRow2, DRow4, DRow5, DRow6, DRow7;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        int i = 1;
        int Count = 0;

        SqlConnection con;
        SqlCommand cmd;

        public FrmCNCProductionEntryNew()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocCode.Text != "")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntHd", "IncNo",  "AccYear", TxtAccYear.Text,"LocationCode", TxtLocCode.Text);
                    TxtProdno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtProdDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtProdDt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtProdDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                    CmbProdType.Enabled = true;

                    

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        protected void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntHd", "IncNo",  "AccYear", TxtAccYear.Text,"LocationCode", TxtLocCode.Text);
                    TxtProdno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtProdDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtProdDt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtProdDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                    CmbProdType.Enabled = true;



                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //**//  
                case "Location":
                    SW.SWComSearch("CNCProductionCallsearch", "Location", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "Machine":
                    SW.SWComSearch("CNCProductionCallsearch", "Machine", "Machine", "", "", "", "", "", "", "", "", "");
                    break;
                case "BinNo":

                    if (MdlAuto.CompanyName == "TECKNOWELD ALLOYS INDIA PRIVATE LTD." || MdlAuto.CompanyName == "TECKNOWELD ALLOYS OVERSEAS PVT LTD")
                    {
                        SW.SWComSearch("CNCProductionCallsearch", "FGITEM", "BinNo", TxtLocCode.Text, CmbProdType.Text, "", "", "", "", "", "", "");
                    }
                    else
                    {
                        if (Cmbjobcardtype.Text == "General")
                        {
                            SW.SWComSearch("CNCProductionCallsearch", "BinNo", "BinNo", TxtLocCode.Text, CmbProdType.Text, "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("CNCProductionCallsearch", "RWBinNo", "BinNo", TxtLocCode.Text, CmbProdType.Text, "", "", "", "", "", "", "");
                        }
                    }
           
                    break;

                case "OperationNew":
                    if (MdlAuto.CompanyName == "TECKNOWELD ALLOYS INDIA PRIVATE LTD." || MdlAuto.CompanyName == "TECKNOWELD ALLOYS OVERSEAS PVT LTD")
                    {
                        SW.SWComSearch("CNCProductionCallsearch", "Operation1", "OperationNew", TxtItemCode.Text, TxtMacCode.Text, TxtBinNo.Text, TxtJobCardNo.Text, TxtLocCode.Text, "", "", "", "");
                    }
                    else
                    {
                        if (Cmbjobcardtype.Text == "General")
                        {
                            SW.SWComSearch("CNCProductionCallsearch", "OperationNew", "OperationNew", TxtItemCode.Text, TxtMacCode.Text, TxtBinNo.Text, TxtJobCardNo.Text, TxtLocCode.Text, "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("CNCProductionCallsearch", "RWOperationNew", "OperationNew", TxtItemCode.Text, TxtMacCode.Text, TxtBinNo.Text, TxtJobCardNo.Text, TxtLocCode.Text, "", "", "", "");

                        }
                    }
                 
                    break;       

                case "Employee":
                    SW.SWComSearch("CNCProductionCallsearch", "Employee", "Employee", "", "", "", "", "", "", "", "", "");
                    break;
                case "Filter1":
                    SW.SWComSearch("CNCProductionCallsearch", "Filter1", "Filter1", TxtSBinNo.Text, TxtSItemCode.Text, TxtSJobCardNo.Text, TxtSReItemCode.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter2":
                    SW.SWComSearch("CNCProductionCallsearch", "Filter2", "Filter2", TxtSBinNo.Text, TxtSItemCode.Text, TxtSProdNo.Text, TxtSReItemCode.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter3":
                    SW.SWComSearch("CNCProductionCallsearch", "Filter3", "Filter3", TxtSJobCardNo.Text, TxtSItemCode.Text, TxtSProdNo.Text, TxtSReItemCode.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter4":
                    SW.SWComSearch("CNCProductionCallsearch", "Filter4", "Filter4", TxtSJobCardNo.Text, TxtSItemCode.Text, TxtSProdNo.Text, TxtSBinNo.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter5":
                    SW.SWComSearch("CNCProductionCallsearch", "Filter5", "Filter5", TxtSJobCardNo.Text, TxtSReItemCode.Text, TxtSProdNo.Text, TxtSBinNo.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "RewReason":
                    SW.SWComSearch("CNCProductionCallsearch", "RewReason", "RewReason", "", "", "", "", "", "", "", "", "");
                    // SW.SWComSearch("select ReasonCode,ReasonName from Tbl_Reason where ReasonType='Quality'", "RewReason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "RejReason":
                    SW.SWComSearch("CNCProductionCallsearch", "RejReason", "RejReason", "", "", "", "", "", "", "", "", "");
                    //SW.SWComSearch("select ReasonCode,ReasonName from Tbl_Reason where ReasonType='Quality'", "RejReason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SLocation":
                    TxtSLocationCode.Text = FrmViewNew.listvar;
                    break;
                case "Location":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    CodeGen();
                    break;
                case "Machine":
                    TxtMacCode.Text = FrmViewNew.listvar;
                    TxtMacName.Text = FrmViewNew.ListSubVar;
                    
                    //Callsearch("BinNo");
                    //SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    //FrmV.ShowDialog(this);
                    
                    ShitDetails();



                 
                    break;
                case "BinNo":  
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text =  FrmViewNew.ListSubVar; 
                    TxtJobCardNo.Text = FrmViewNew.ListSubVar1; 
                    TxtCustPartNo.Text =FrmViewNew.ListSubVar2; 
                    TxtStkQty.Text = "0";
                   
                    //Callsearch("OperationNew");
                    //SWOT_MFG.FrmViewNew FrmV2 = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    //FrmV2.ShowDialog(this);


                    break;
                case "RejReason":
                    if (SW.SWGridCheckReapted(GrdRej, FrmViewNew.listvar, 0))
                    {
                        GrdRej.Rows.Add();
                     int RowCount = GrdRej.RowCount;
                        GrdRej.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                        GrdRej.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                        GrdRej.Rows[RowCount - 2].Cells[2].Selected = true;
                        GrdRej.CurrentCell = GrdRej.Rows[RowCount - 2].Cells[2];
                    }
                    else
                    {
                        MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                    }
                    break;
                case "RewReason":
                    if (SW.SWGridCheckReapted(GrdRw, FrmViewNew.listvar, 0))
                    {
                        GrdRw.Rows.Add();
                        int RowCount = GrdRw.RowCount;
                        GrdRw.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                        GrdRw.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                        GrdRw.Rows[RowCount - 2].Cells[2].Selected = true;
                        GrdRw.CurrentCell = GrdRw.Rows[RowCount - 2].Cells[2];
                    }
                    else
                    {
                        MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                    }
                    break;
                case "OperationNew":

                    if (MdlAuto.CompanyName == "TECKNOWELD ALLOYS INDIA PRIVATE LTD." || MdlAuto.CompanyName == "TECKNOWELD ALLOYS OVERSEAS PVT LTD")
                    {
                        TxtRetItemCode.Text = "";
                        TxtRetItemName.Text = "";
                        TxtOperatorCode.Text = "";
                        TxtOperatorName.Text = "";
                        TxtStkQty.Text = "0";


                        TxtOperatorCode.Text = FrmViewNew.listvar;
                        TxtOperatorName.Text = FrmViewNew.ListSubVar;
                        TxtRetItemCode.Text = FrmViewNew.ListSubVar1;
                        TxtRetItemName.Text = FrmViewNew.ListSubVar2;
                        TxtPartType.Text = FrmViewNew.ListSubVar3;

                        string RCode = "", AltOpCode = "";
                        int opno = 0;
                        String FlowRevisionNo = Convert.ToString(SW.SWGet_Name("ProcessRevisionNo", "ViwJobCard", "SubAssJobCardNo", TxtJobCardNo.Text));
                        opno = Convert.ToInt16(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessrev", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", ""));
                        int PrevOPNo = 0;
                        if (opno == 10)
                        {
                            double NCPB = 0, NCPBAlter = 0;
                            DataTable dt1 = new DataTable();
                            dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, TxtItemCode.Text, opno.ToString(), "", "SWIPStock1");

                            String Sqm = Convert.ToString(SW.SWGet_Name("TotalSqm", "tbl_prdentstk", "partno", TxtItemCode.Text));
                            String Bead = Convert.ToString(SW.SWGet_Name("TotalBead", "tbl_prdentstk", "partno", TxtItemCode.Text));

                            if (Sqm == "")
                            {
                                if (dt.Rows.Count > 0)
                                {
                                    string a = SW.SWGet_Name("NCPB", "Tbl_BOMDt", "PartCode", TxtItemCode.Text);
                                    if (a != "")
                                    {
                                        NCPB = Convert.ToDouble(a);
                                    }
                                    else
                                    {
                                        NCPB = 0.00;
                                    }
                                    string g = SW.SWGet_Name("NCPB", "Tbl_BOMAlternateItem", "PartCode", TxtItemCode.Text);
                                    if (g != "")
                                    {
                                        NCPBAlter = Convert.ToDouble(g);
                                    }
                                    else
                                    {
                                        NCPBAlter = 0.00;
                                    }
                                    if (NCPB > 0)
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()) * NCPB);
                                    }
                                    else if (NCPBAlter > 0)
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()) * NCPBAlter);
                                    }
                                    else
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()));
                                    }
                                }
                                else
                                {
                                    TxtStkQty.Text = "0";
                                }
                            }
                            else
                            {
                                double id = Convert.ToDouble(SW.SWGetMaxCode("tbl_prdentstk", "Id", "JobCardNo", "partno", TxtItemCode.Text, TxtJobCardNo.Text));
                                id = id - 1;
                                String ProdNo = Convert.ToString(SW.SWGet_Name("ProductionNo", "tbl_prdentstk", "Id", Convert.ToString(id)));
                                if (dt.Rows.Count > 0)
                                {
                                    string a = SW.SWGet_Name("NCPB", "Tbl_BOMDt", "PartCode", TxtItemCode.Text);
                                    if (a != "")
                                    {
                                        NCPB = Convert.ToDouble(a);
                                    }
                                    else
                                    {
                                        NCPB = 0.00;
                                    }
                                    string g = SW.SWGet_Name("NCPB", "Tbl_BOMAlternateItem", "PartCode", TxtItemCode.Text);
                                    if (g != "")
                                    {
                                        NCPBAlter = Convert.ToDouble(g);
                                    }
                                    else
                                    {
                                        NCPBAlter = 0.00;
                                    }
                                    if (NCPB > 0)
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()) * NCPB);
                                    }
                                    else if (NCPBAlter > 0)
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()) * NCPBAlter);
                                    }
                                    else
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()));
                                    }
                                }
                                else
                                {
                                    TxtStkQty.Text = "0";
                                }

                                String Status = Convert.ToString(SW.SWGet_Name("Status", "tbl_prdenthd", "ProductionNo", ProdNo));
                                if (Status == "InProcess")
                                {
                                    TxtTotalSqm.Text = Sqm;
                                    //TxtTotalBead.Text = Bead;

                                    DataTable dt2 = new DataTable();
                                    dt2 = BL.SelectProdEntryNew(ProdNo, "", "", "", "", "", "PrdCost");
                                    int row1 = dt2.Rows.Count;
                                    if (row1 > 0)
                                    {
                                        for (int i = 0; i < row1; i++)
                                        {
                                            PrdEntProcess.Rows.Add();
                                            PrdEntProcess.Rows[i].Cells[0].Value = Convert.ToDateTime(dt2.Rows[i]["Date"].ToString()).ToString("dd/MM/yyyy");
                                            PrdEntProcess.Rows[i].Cells[1].Value = dt2.Rows[i]["PlateNo"].ToString();
                                            PrdEntProcess.Rows[i].Cells[2].Value = dt2.Rows[i]["Shift"].ToString();
                                            PrdEntProcess.Rows[i].Cells[3].Value = dt2.Rows[i]["Bead"].ToString();
                                            PrdEntProcess.Rows[i].Cells[4].Value = dt2.Rows[i]["SqM"].ToString();
                                            PrdEntProcess.Rows[i].Cells[5].Value = dt2.Rows[i]["Torch"].ToString();
                                            PrdEntProcess.Rows[i].Cells[6].Value = dt2.Rows[i]["DownTime"].ToString();
                                        }
                                    }
                                }
                            }
                        }
                    }

                    else
                    {
                        TxtRetItemCode.Text = "";
                        TxtRetItemName.Text = "";
                        TxtOperatorCode.Text = "";
                        TxtOperatorName.Text = "";
                        TxtStkQty.Text = "0";


                        TxtOperatorCode.Text = FrmViewNew.listvar;
                        TxtOperatorName.Text = FrmViewNew.ListSubVar;
                        TxtRetItemCode.Text = FrmViewNew.ListSubVar1;
                        TxtRetItemName.Text = FrmViewNew.ListSubVar2;
                        TxtPartType.Text = FrmViewNew.ListSubVar3;

                        string DuyalFlag = "";
                        string CurrentCategory = "";
                        DataTable dt = new DataTable();
                        if (Cmbjobcardtype.Text == "General")
                        {
                            string RCode = "", AltOpCode = "";
                            int opno = 0;
                            String FlowRevisionNo = Convert.ToString(SW.SWGet_Name("ProcessRevisionNo", "ViwJobCard", "SubAssJobCardNo", TxtJobCardNo.Text));
                            opno = Convert.ToInt16(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessrev", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "RevNo", FlowRevisionNo));
                            int PrevOPNo = 0;
                            if (opno == 10)
                            {
                                double NCPB = 0, NCPBAlter = 0;
                                DataTable dt1 = new DataTable();
                                dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, TxtItemCode.Text, opno.ToString(), "", "SWIPStock");
                                if (dt.Rows.Count > 0)
                                {
                                    string a = SW.SWGet_Name("NCPB", "Tbl_BOMDt", "PartCode", TxtItemCode.Text);
                                    if (a != "")
                                    {
                                        NCPB = Convert.ToDouble(a);
                                    }
                                    else
                                    {
                                        NCPB = 0.00;
                                    }
                                    string g = SW.SWGet_Name("NCPB", "Tbl_BOMAlternateItem", "PartCode", TxtItemCode.Text);
                                    if (g != "")
                                    {
                                        NCPBAlter = Convert.ToDouble(g);
                                    }
                                    else
                                    {
                                        NCPBAlter = 0.00;
                                    }
                                    if (NCPB > 0)
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()) * NCPB);
                                    }
                                    else if (NCPBAlter > 0)
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()) * NCPBAlter);
                                    }
                                    else
                                    {
                                        TxtStkQty.Text = Convert.ToString(Convert.ToDouble(dt.Rows[0]["Quantity"].ToString()));
                                    }
                                }
                                else
                                {
                                    TxtStkQty.Text = "0";
                                }
                            }
                            else
                            {

                                PrevOPNo = opno - 10;
                            Repeat:
                                //String PartCode = SW.SWGet_NameTwo("ItemCode", "Tbl_FlowProcessrev", "RetItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "REvno", FlowRevisionNo);
                                //string partcode=
                                // String NCPB = SW.SWGet_Name("NCPB", "Tbl_FlowProcessDt", "RetItemCode", DTPart.Rows[inti]["RetItemCode"].ToString());
                                // BomRevisionNo = Convert.ToDouble(SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString()));
                                //String FlowRevisionNo = Convert.ToString(SW.SWGet_Name("ProcessRevisionNo", "ViwJobCard", "SubAssJobCardNo", TxtJobCardNo.Text));
                                RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessrev", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "RevNo", FlowRevisionNo));
                                string OpType = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessrev", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "RevNo", FlowRevisionNo);
                                //    AltOpCode = Convert.ToString(SW.SWGetTblFld("AltOpCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                                Double StockQty = 0;

                                StockQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_PartStock", "ItemCode", RCode, "JobCardNo", TxtJobCardNo.Text));
                                if (StockQty == 0)
                                {

                                    if (OpType == "Secondary")
                                    {
                                        PrevOPNo = PrevOPNo - 10;
                                        goto Repeat;
                                    }
                                }

                                //    if (DuyalFlag == "1" && AltOpCode != "" && CurrentCategory == "Alternate")
                                //    {
                                //        PrevOPNo = PrevOPNo - 10;
                                //        goto Repeat;
                                //    }

                                //    if (OpType == "Alternate")
                                //    {
                                //string BinExists = SW.SWGet_NameTwo("BarCode", "ViwDuyalBins", "BarCode", TxtBinNo.Text, "RetItemCode", RCode.ToString());
                                //if (BinExists == "")
                                //{
                                //    PrevOPNo = PrevOPNo - 10;
                                //}

                                // RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessrev", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "RevNo", FlowRevisionNo));
                                //    }
                                dt.Rows.Clear();
                                dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", "SBinStock");
                                if (dt.Rows.Count > 0)
                                {
                                    TxtStkQty.Text = dt.Rows[0]["Quantity"].ToString();

                                }
                                else
                                {
                                    TxtStkQty.Text = "0";
                                }

                            }
                        }
                        else if (Cmbjobcardtype.Text == "Rework")
                        {

                            string RCode = "";
                            int opno = 0;

                            opno = Convert.ToInt16(SW.SWGetTblFld("OpNo", "ViwRWJCProcess", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "RWJcNo", TxtJobCardNo.Text));
                            string StockFlag = "";
                            if (opno == 10)
                            {
                                StockFlag = "ReworkStockType";
                                RCode = TxtItemCode.Text;
                            }
                            else
                            {
                                StockFlag = "PartStockType";
                                int PrevOPNo = opno - 10;
                                RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "ViwRWJCProcess", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "RWJcNo", TxtJobCardNo.Text));
                            }

                            dt.Rows.Clear();
                            dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", StockFlag);
                            if (dt.Rows.Count > 0)
                            {
                                TxtStkQty.Text = dt.Rows[0]["Quantity"].ToString();

                            }
                            else
                            {
                                TxtStkQty.Text = "0";
                            }

                        }



                        TxtPrdQty.Clear();
                        TxtAccQty.Clear();
                        TxtRejQty.Clear();
                        TxtPrdQty.Focus();
                        TxtRejQty.Text = "0";
                        txtReworkQty.Text = "0";
                    }
               
                    break;
                case "Employee":
                    TxtEmployeeCode.Text = FrmViewNew.listvar;
                    txtEmployeeName.Text = FrmViewNew.ListSubVar;
                    break;
                case "Filter1":
                    TxtSProdNo.Text = FrmViewNew.listvar;
                    break;
                case "Filter2":
                    TxtSJobCardNo.Text = FrmViewNew.listvar;
                    break;
                case "Filter3":
                    TxtSBinNo.Text = FrmViewNew.listvar;
                    break;
                case "Filter4":
                    TxtSReItemCode.Text = FrmViewNew.listvar;
                    break;
                case "Filter5":
                    TxtSItemCode.Text = FrmViewNew.listvar;
                    TxtSItemName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertLocation(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertLocation(StrFlagtype);
            }
        }

        private void InsertLocation(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            dt.Rows.Clear();

            string com = TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text;
            DtAllocate4 = DtData4;
            DtAllocate5 = DtData5;
            DtAllocate7 = DtData7;
            DtAllocate1 = DtData1;
            dt = BL.CNCPrdEntryNew(com.ToString(), TxtProdDt.Text, _intIncNo.ToString(), TxtAccYear.Text, CmbShift.Text, TxtRemark.Text,
             SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,
             TxtLocCode.Text, CmbProdType.Text, Cmbjobcardtype.Text, TxtMacCode.Text, TxtMacName.Text, TxtStartTime.Text, TxtEndTime.Text, TxtBinNo.Text, TxtItemCode.Text, TxtItemName.Text,
             TxtPartType.Text, TxtRetItemCode.Text, TxtRetItemName.Text, TxtJobCardNo.Text,
             TxtStkQty.Text, TxtPrdQty.Text, TxtAccQty.Text, TxtRwQty.Text, TxtRejQty.Text, TxtEmployeeCode.Text,TxtOperatorCode.Text,
             txtEmployeeName.Text, txtReworkQty.Text, DTP1.Text, DTP2.Text, CmpStatus.Text, DtAllocate4, DtAllocate5, DtAllocate7, DtAllocate1,TxtTotalSqm.Text,TxtTotalBead.Text);

            //StrErrorResult = SW.CheckErrorinDatatable(dt);
            StrErrorResult = SW.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                TxtLocCode.Clear();
                TxtLocName.Clear();
                TxtMacCode.Clear();
                DtData4.Clear();
                DtData5.Clear();
                DtData7.Clear();
                DtData1.Clear();
                PrdEntProcess.Rows.Clear();
                TxtTotalSqm.Clear();
                TxtTotalBead.Clear();
                TxtMacName.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtCustPartNo.Clear();
                TxtBinNo.Clear();
                TxtJobCardNo.Clear();
                TxtStartTime.Clear();
                TxtEndTime.Clear();
                TxtStkQty.Clear();
                TxtPrdQty.Clear();
                TxtAccQty.Clear();
                TxtRejQty.Clear();
                TxtRwQty.Clear();
                TxtRetItemCode.Clear();
                TxtRetItemName.Clear();
                TxtPartType.Clear();
                TxtEmployeeCode.Clear();
                txtEmployeeName.Clear();
                TxtRemark.Clear();
                TxtProdno.Clear();
                TxtAccYear.Clear();
                TxtProdDt.Clear();
                txtBinHistory.Clear();
                CmbShift.SelectedIndex = -1;
                CmbProdType.SelectedIndex = -1;
                Cmbjobcardtype.SelectedIndex = -1;
                SW.SetFunctionalrights("Production", "CNC Production Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                /// FillGrid();
                CmbProdType.Text = "FG";
                //CmbShift.Text = "General";
                Cmbjobcardtype.Text = "General";
                txtEmployeeName.Text = MdlAuto.StrUserName;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                Count = 0;
                // AutoCostCenterCode();
                CodeGen();
                TxtMacName.Focus();

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocCode.Focus();
                    return;
                }

                if (Cmbjobcardtype.Text == "")
                {
                    MessageBox.Show("Jobcard Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocCode.Focus();
                    return;
                }

                if (Convert.ToDouble(TxtRejQty.Text) > 0) 
                {
                    if(DtData5.Rows.Count==0)
                    {

                    MessageBox.Show("Rejection Reason Should Be Must", SW.strCompanyName);
                    button2.Focus();
                    return;
                    }
                }
                if (TxtTotalSqm.Visible == false)
                {
                    if (Convert.ToDouble(txtReworkQty.Text) > 0)
                    {
                        if (DtData4.Rows.Count == 0)
                        {

                            MessageBox.Show("ReWork Reason Should Be Must", SW.strCompanyName);
                            BtnCondQtyReason.Focus();
                            return;
                        }
                    }
                }

                if (TxtMacName.Text == "")
                {
                    MessageBox.Show("Machine No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtMacName.Focus();
                    return;
                }
                //if (TxtBinNo.Text == "")
                //{
                //    MessageBox.Show("Bin No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtBinNo.Focus();
                //    return;
                //}

                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Item Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtItemCode.Focus();
                    return;
                }
                if (CmbShift.Text == "")
                {
                    MessageBox.Show("Shift should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbShift.Focus();
                    return;
                }

                if (TxtStartTime.Text == "HH:MM")
                {
                    MessageBox.Show("StartTime should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtStartTime.Focus();
                    return;
                }

                if (TxtEndTime.Text == "HH:MM")
                {
                    MessageBox.Show("EndTime not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEndTime.Focus();
                    return;
                }

                if (CmpStatus.Text == "")
                {
                    MessageBox.Show("Status should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmpStatus.Focus();
                    return;
                }
                 if (TxtOperatorName.Text == "")
                {
                    MessageBox.Show("Operation Name should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtOperatorName.Focus();
                    return;
                }
                if (TxtJobCardNo.Text == "")
                {
                    MessageBox.Show("JobCard No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtJobCardNo.Focus();
                    return;
                }
                if (TxtPrdQty.Text == "")
                {
                    MessageBox.Show("Production Qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPrdQty.Focus();
                    return;
                }
                if (CmpStatus.Text == "")
                {
                    if (TxtAccQty.Text == "" || TxtAccQty.Text == "0")
                    {
                        MessageBox.Show("Accepted Qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtAccQty.Focus();
                        return;
                    }
                }

                else
                {
                    if (SW.ValidateForm(this))
                    {
                        Count = 0;
                        //FillJobGrid();
                        if (Count == 1)
                        {
                            return;

                        }
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    if (MdlAuto.CompanyName == "TECKNOWELD ALLOYS INDIA PRIVATE LTD." || MdlAuto.CompanyName == "TECKNOWELD ALLOYS OVERSEAS PVT LTD")
                    {
                        label36.Visible = true;
                        label37.Visible = true;
                        TxtTotalSqm.Visible = true;
                        TxtTotalBead.Visible = true;
                    }
                    SW.SetFunctionalrights("Production", "CNC Production Entry");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    TxtTotalSqm.Clear();
                    TxtTotalBead.Clear();
                    PrdEntProcess.Rows.Clear();
                    TxtLocCode.Clear();
                    TxtLocName.Clear();
                    TxtMacCode.Clear();
                    TxtMacName.Clear();
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                    TxtCustPartNo.Clear();
                    TxtBinNo.Clear();
                    TxtJobCardNo.Clear();
                    TxtStartTime.Clear();
                    TxtEndTime.Clear();
                    TxtStkQty.Clear();
                    TxtPrdQty.Clear();
                    TxtAccQty.Clear();
                    TxtRejQty.Clear();
                    TxtRwQty.Clear();
                    TxtRetItemCode.Clear();
                    TxtRetItemName.Clear();
                    TxtPartType.Clear();
                    TxtEmployeeCode.Clear();
                    txtEmployeeName.Clear();
                    TxtRemark.Clear();
                    TxtProdno.Clear();
                    TxtAccYear.Clear();
                    TxtProdDt.Clear();
                    txtBinHistory.Clear();
                    StrAction = "Save";                  
                    txtEmployeeName.Text = MdlAuto.StrUserName;
                    TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                    TxtLocName.Focus();
                    CmbProdType.Text = "FG";
                    //CmbShift.Text = "General";
                    Cmbjobcardtype.Text = "General";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    Count = 0;
                    CodeGen();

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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocationCode.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectProdEntryNew("", "", "", "", "", "", "FillGrid");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["ProductionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["BinNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = selectDtData.Rows[i]["JobCardNo"].ToString();
                    GrdType.Rows[i].Cells[4].Value = selectDtData.Rows[i]["PartNo"].ToString();
                    GrdType.Rows[i].Cells[5].Value = selectDtData.Rows[i]["OperationName"].ToString();
                    GrdType.Rows[i].Cells[6].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdType);

        }

        private void FillProcessDEtails()
        {
            GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectProdEntryNew(TxtSProdNo.Text, TxtJobCardNo.Text, TxtSBinNo.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "Process");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["ProductionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["BinNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = selectDtData.Rows[i]["JobCardNo"].ToString();
                    GrdType.Rows[i].Cells[4].Value = selectDtData.Rows[i]["PartNo"].ToString();
                    GrdType.Rows[i].Cells[5].Value = selectDtData.Rows[i]["OperationName"].ToString();
                    GrdType.Rows[i].Cells[6].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdType);
        }



        private void FillShowAll()
        {
            GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectProdEntryNew(TxtSProdNo.Text, TxtJobCardNo.Text, TxtSBinNo.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "ShowAll");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["ProductionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["BinNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = selectDtData.Rows[i]["JobCardNo"].ToString();
                    GrdType.Rows[i].Cells[4].Value = selectDtData.Rows[i]["PartNo"].ToString();
                    GrdType.Rows[i].Cells[5].Value = selectDtData.Rows[i]["OperationName"].ToString();
                    GrdType.Rows[i].Cells[6].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdType);
        }


        private void FrmLocation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void FrmLocation_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Production", "CNC Production Entry");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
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

        private void FrmLocation_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLocation_Load(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.CompanyName == "TECKNOWELD ALLOYS INDIA PRIVATE LTD." || MdlAuto.CompanyName == "TECKNOWELD ALLOYS OVERSEAS PVT LTD")
                {
                    label36.Visible = true;
                    label37.Visible = true;
                    TxtTotalSqm.Visible = true;
                    TxtTotalBead.Visible = true;
                }
                SW.SetFunctionalrights("Production", "CNC Production Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                CmbProdType.Text = "FG";
                //CmbShift.Text = "General";
                Cmbjobcardtype.Text = "General";
                CmbProdType.Enabled = false;
                TxtLocCode.Focus();
                TxtRwQty.Text = "0";
                TxtRejQty.Text = "0";
                txtEmployeeName.Text = MdlAuto.StrUserName;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
               
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                TxtMacName.Focus();

                TxtStartTime.ForeColor = Color.Gray;
                TxtStartTime.Text = "HH:MM";
                this.TxtStartTime.Leave += new System.EventHandler(this.TxtStartTime_Leave);
                this.TxtStartTime.Enter += new System.EventHandler(this.TxtStartTime_Enter);
                TxtEndTime.ForeColor = Color.Gray;
                TxtEndTime.Text = "HH:MM";
                this.TxtEndTime.Leave += new System.EventHandler(this.TxtEndTime_Leave);
                this.TxtEndTime.Enter += new System.EventHandler(this.TxtEndTime_Enter);

                DtData4.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Quantity", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData5.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Quantity", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData5.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData5.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData7.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ToolCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ToolName", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ToolLife", typeof(string)));
                DtData7.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData7.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData1.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Date", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PlateNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Shift", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Bead", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SqM", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Torch", typeof(string)));
                DtData1.Columns.Add(new DataColumn("DownTime", typeof(string)));

                //PrdEntProcess.Rows[0].Cells[3].

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Digit()
        {
            //if (TxtStkQty.Text == "") TxtStkQty.Text = "0";
            //if (TxtPrdQty.Text == "") TxtPrdQty.Text = "0";
            //if (TxtAccQty.Text == "") TxtAccQty.Text = "0";
            //if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
                      
        }
        public void DisplayHeaderTable(String ProductionNo, String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectProdEntryNew(ProductionNo, "", "", "", "", "", "SelectHd");
                if (dt.Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= dt.Rows.Count - 1)
                    {
                        if (Convert.ToString(dt.Rows[i]["ProductionDate"]) == "")
                        {
                            TxtProdDt.Text = "";
                        }
                        else
                        {
                            TxtProdDt.Text = (Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy"));
                        }
                        CmbShift.Items.Clear();
                        CmbShift.Items.Add(dt.Rows[0]["Shift"].ToString());
                        CmbShift.Text = dt.Rows[0]["Shift"].ToString();
                        //CmbShift.Text = dt.Rows[i]["Shift"].ToString();
                        TxtRemark.Text = dt.Rows[i]["Remarks"].ToString();
                        CmbProdType.Text = dt.Rows[i]["ProductType"].ToString();
                        Cmbjobcardtype.Text = dt.Rows[i]["JobcardType"].ToString();
                        TxtMacCode.Text = dt.Rows[i]["MachineCode"].ToString();
                        TxtMacName.Text = dt.Rows[i]["MachineName"].ToString();

                        if (dt.Rows[0]["StartTime"].ToString() !=""  && dt.Rows[0]["EndTime"].ToString() !="")
                        {
                            TxtStartTime.Text = Convert.ToDateTime(dt.Rows[0]["StartTime"]).ToString("HH:mm");
                            TxtEndTime.Text = Convert.ToDateTime(dt.Rows[0]["EndTime"]).ToString("HH:mm");
                        }
                        TxtBinNo.Text = dt.Rows[i]["BinNo"].ToString();
                        TxtItemCode.Text = dt.Rows[i]["PartNo"].ToString();
                        TxtItemName.Text = dt.Rows[i]["PartName"].ToString();
                        TxtCustPartNo.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                        TxtPartType.Text = dt.Rows[i]["PartType"].ToString();
                        TxtRetItemCode.Text = dt.Rows[i]["RetItemCode"].ToString();
                        TxtRetItemName.Text = dt.Rows[i]["RetItemName"].ToString();
                        TxtJobCardNo.Text = dt.Rows[i]["JobCardNo"].ToString();
                        TxtStkQty.Text = dt.Rows[i]["StockQty"].ToString();
                        TxtPrdQty.Text = dt.Rows[i]["PrdQty"].ToString();
                        TxtAccQty.Text = dt.Rows[i]["AcceptQty"].ToString();
                        TxtRwQty.Text = dt.Rows[i]["ReworkQty"].ToString();
                        TxtRejQty.Text = dt.Rows[i]["RejectQty"].ToString();
                        TxtOperatorCode.Text = dt.Rows[i]["OPCode"].ToString();
                        TxtOperatorName.Text = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", dt.Rows[i]["OPCode"].ToString());
                        TxtEmployeeCode.Text = dt.Rows[i]["EmployeeCode"].ToString();
                        txtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        if (txtEmployeeName.Text == "")
                        {
                            txtEmployeeName.Text = SW.SWGet_Name("UserName", "Tbl_Logindetails", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        }
                        txtReworkQty.Text = SW.SWGet_Name("Remarks", "Tbl_PrdEntJob", "ProductionNo", ProductionNo);
                        DTP1.Text = dt.Rows[i]["StartDate"].ToString();
                        DTP2.Text = dt.Rows[i]["EndDate"].ToString();
                        CmpStatus.Text = dt.Rows[i]["Status"].ToString();
                        TxtTotalSqm.Text = dt.Rows[i]["TotalSqm"].ToString();
                        TxtTotalBead.Text = dt.Rows[i]["TotalBead"].ToString();
                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayRew( String ProductionNo,String Type)
        {
            try
            {
                DtData4 = BL.SelectProdEntryNew(ProductionNo, "","", "", "", "",Type);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayRej( String ProductionNo,String Type)
        {
            try
            {
                DtData5 = BL.SelectProdEntryNew(ProductionNo, "", "", "", "", "", Type);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayTool( String ProductionNo,String Type)
        {
            try
            {
                DtData7 = BL.SelectProdEntryNew(ProductionNo, "", "", "", "", "",Type);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 7)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        SW.SWFormButtonStatus(this, StrAction);
                        TxtLocCode.Text = GrdType.CurrentRow.Cells[6].Value.ToString();
                        TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtProdno.Text = sps[0].Substring(Convert.ToInt32(TxtLocCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayRew(Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"SelectRew");
                        DisplayRej(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectRej");
                        DisplayTool(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectTool");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectCost");
                        tabControl1.SelectedTab = Add;
                       // CmbShift.Focus();
                        CmbProdType.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        //FrmLocation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectProdEntryNew(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "", "", "", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                CodeGen();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            FillGrid();
                        }
                        //}
                        // }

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

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtStateName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void txtStateName_Enter(object sender, EventArgs e)
        {


        }

        private void txtStateName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtStateName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtStateName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtMacName.Focus();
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

        private void TxtLocationCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtLocName, LblF1, 0);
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

        private void TxtLocationCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtMacName.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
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

        private void TxtLocationCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtMacName.Focus();
                    }
                    e.Handled = true;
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

        private void TxtLocationCategory_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationCategory_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {

        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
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

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocationCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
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

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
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

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    GrdType.Rows.Clear();
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.SelectLocation(TxtSLocationCode.Text, "Select");
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                            GrdType.Rows[i].Cells[1].Value = selectDtData.Rows[i]["LocationName"].ToString();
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

        private void TxtShortName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtShortName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtShortName_Validated(object sender, EventArgs e)
        {

        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        CodeGen();
                        txtEmployeeName.Text = MdlAuto.StrUserName;
                        TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                        }
                        CmbProdType.Text = "FG";
                        //CmbShift.Text = "General";
                        Cmbjobcardtype.Text = "General";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

                    }
                }
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    CodeGen();
                    txtEmployeeName.Text = MdlAuto.StrUserName;
                    TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    CmbProdType.Text = "FG";
                    //CmbShift.Text = "General";
                    Cmbjobcardtype.Text = "General";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        CodeGen();
                        txtEmployeeName.Text = MdlAuto.StrUserName;
                        TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                        }
                        CmbProdType.Text = "FG";
                        //CmbShift.Text = "General";
                        Cmbjobcardtype.Text = "General";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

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

        private void TxtMail_Validated(object sender, EventArgs e)
        {

        }

        private void TxtOffph_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtPricePanelNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtPricePanelNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void CmbLocationtype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbGst_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void txtGst_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtStartTime_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }

        private void TxtStartTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtStartTime);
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

        private void TxtEndTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtEndTime);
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

        private void TxtEndTime_Validated(object sender, EventArgs e)
        {
            try
            {
                DateTime StartDate;
                DateTime FinalDate;
                if (TxtStartTime.Text != "")
                {
                    if (TxtEndTime.Text != "")
                    {
                        if (TxtEndTime.Text.Length == 5)
                        {
                            if (((DTP1.Text != "") && (DTP2.Text != "")) && ((TxtStartTime.Text != "") && (TxtEndTime.Text != "")))
                            {
                                StartDate = DateTime.Parse(Convert.ToString(DTP1.Text) + " " + Convert.ToString(TxtStartTime.Text));
                                FinalDate = DateTime.Parse(Convert.ToString(DTP2.Text) + " " + Convert.ToString(TxtEndTime.Text));

                                TimeSpan t = FinalDate - StartDate;
                                Double Hours = t.TotalHours;

                                //TimeSpan TS;
                                //DateTime DT1 = Convert.ToDateTime(TxtStartTime.Text);
                                //DateTime DT2 = Convert.ToDateTime(TxtEndTime.Text);
                                //TS = DT2 - DT1;


                                if (Convert.ToDateTime(FinalDate) < Convert.ToDateTime(StartDate))
                                {
                                    MessageBox.Show("End Time Should Not Be Lesthen Start Time", CompanyName);
                                    TxtEndTime.Clear();
                                    TxtEndTime.Focus();
                                }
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

        private void TxtMacName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtBinNo.Focus();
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

        private void TxtMacName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Machine");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtBinNo.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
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

        private void TxtMacName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtBinNo.Focus();
                    }
                    e.Handled = true;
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

        private void TxtBinNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    Callsearch("BinNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtOperatorName.Focus();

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

        private void TxtBinNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                   if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("BinNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtOperatorName.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }

                    e.Handled = true;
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

        private void TxtOperatorName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("OperationNew");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtPrdQty.Focus();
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

        private void TxtOperatorName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("OperationNew");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtPrdQty.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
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

        private void TxtOperatorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("OperationNew");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtPrdQty.Focus();
                    }
                    e.Handled = true;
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

        private void txtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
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

        private void txtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtSProdNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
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

        private void TxtSProdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter1");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter1");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter2");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtSReItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter4");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtSBinNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter3");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter5");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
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

        private void TxtSReItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter4");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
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

        private void TxtSBinNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter3");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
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

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter5");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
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

        private void TxtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter2");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter4");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBinNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter3");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter5");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdNo_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtSJobCardNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSReItemCode_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSBinNo_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtSItemCode_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSProdNo.Clear();
            TxtSBinNo.Clear();
            TxtSJobCardNo.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtSReItemCode.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            FillShowAll();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtSProdNo.Clear();
            TxtSBinNo.Clear();
            TxtSJobCardNo.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtSReItemCode.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtAccQty.Text), e);          
            
        }

        private void TxtRwQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRwQty.Text), e);
        }

        private void TxtPrdQty_KeyPress(object sender, KeyPressEventArgs e)
       {
            SW.SWNumeric(Convert.ToString(TxtPrdQty.Text), e);
            //TxtRejQty.Clear();
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtRejQty.Text), e);
        }

        private void TxtPrdQty_TextChanged(object sender, EventArgs e)
        {
            Digit();
            if (TxtStkQty.Text != "" && TxtPrdQty.Text != "")
            {
                if (Convert.ToDouble(TxtStkQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
                {
                    MessageBox.Show("Stock Qty Should Not Gtreater than Prod Qty");
                    TxtPrdQty.Text = "0";
                    return;
                }
            }
        }

        private void TxtAccQty_TextChanged(object sender, EventArgs e)
        {
            Digit();
            if (TxtPrdQty.Text != "" && TxtAccQty.Text != "")
            {
                if (Convert.ToDouble(TxtPrdQty.Text) < Convert.ToDouble(TxtAccQty.Text))
                {
                    MessageBox.Show("Prod Qty Should Not Gtreater than Acc Qty");
                    TxtAccQty.Text = "0";
                    return;
                }
            }
            //if (TxtAccQty.Text != "")            
            //{

                //if (TxtPrdQty.Text != "")
                //{
            if (TxtAccQty.Text != "" && TxtPrdQty.Text != "")
            {
                if (Convert.ToDouble(TxtPrdQty.Text) >= Convert.ToDouble(TxtAccQty.Text))
                {
                    string a = Math.Round((Convert.ToDouble(TxtPrdQty.Text) - Convert.ToDouble(TxtAccQty.Text))).ToString();
                    TxtRejQty.Text = a;
                }

            }

                //}

           // }

            if (Convert.ToDouble(TxtRejQty.Text) > 0)
            {
                TxtRejQty.BackColor = Color.Red;
            }
            else
            {
                TxtRejQty.BackColor = Color.White;
            }
            
            
        }

        private void TxtRwQty_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAccQty_Validated(object sender, EventArgs e)
        {

            //if (TxtAccQty.Text != "")
            //{


            //    if (TxtPrdQty.Text != "")
            //    {
            //        if (TxtAccQty.Text != "")
            //        {
            //            if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
            //            {
            //                TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtPrdQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
            //                // TxtRwQty.Text = Math.Round((Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRejQty.Text)), 2).ToString();
            //            }

            //        }

            //    }

            //}
         
        }

        private void TxtRejQty_Validated(object sender, EventArgs e)
        {
            //Digit();
            //if (TxtRejQty.Text != "")
            //{

            //    if (TxtPrdQty.Text != "")
            //    {
            //        if (TxtAccQty.Text != "")
            //        {
            //            if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
            //            {

            //                TxtRwQty.Text = Math.Round((Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRejQty.Text)), 2).ToString();
            //            }

            //        }

            //    }
            //}
            //if (Convert.ToDouble(TxtRejQty.Text) > 0)
            //{
            //    TxtRejQty.BackColor = Color.Red;
            //}
        }

        private void TxtRejQty_TextChanged(object sender, EventArgs e)
        {
            //Digit();
            //if (TxtAccQty.Text != "" && TxtRejQty.Text != "")
            //{
            //    if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtRejQty.Text))
            //    {
            //        MessageBox.Show("Acc Qty Should Not Gtreater than Rej Qty");
            //        TxtRejQty.Text = "0";
            //        return;
            //    }
            //}
        }

        private void TxtAccQty_Leave(object sender, EventArgs e)
        {
           
          
        }

        private void TxtRejQty_Leave(object sender, EventArgs e)
        {
        }

        private void TxtEndTime_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEndTime_Leave(object sender, EventArgs e)
        {
            if (TxtEndTime.Text.Length == 0)
            {
                TxtEndTime.Text = "HH:MM";
                TxtEndTime.ForeColor = Color.Gray;
            }
        }

        private void RdoScanningProcess_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void TxtBinNo_TextChanged(object sender, EventArgs e)
        {
           

                //if (TxtBinNo.Text.Length > 7)
                //{
                //    if (SW.SWGet_Name("BinNo", "TBl_PartStock", "BinNo", TxtBinNo.Text) != "")
                //    {

                //        DataTable dt = new DataTable();
                //        dt = BL.SelectProdEntryNew(TxtBinNo.Text, "",TxtBinNo.Text, "", "", "", "BinDetails");
                //        if (dt.Rows.Count > 0)
                //        {
                //            TxtJobCardNo.Text = dt.Rows[0]["JobCardNo"].ToString();
                //            TxtItemCode.Text = dt.Rows[0]["MainItem"].ToString();
                //            TxtItemName.Text = dt.Rows[0]["ItemName"].ToString();
                //            TxtCustPartNo.Text = dt.Rows[0]["CustomerPartNo"].ToString();
                //            CmbProdType.Text = dt.Rows[0]["ProductType"].ToString();
                //        }
                //        else
                //        {
                //            MessageBox.Show("This Bin Stock Not Available", SW.strCompanyName);
                //            return;
                //        }

                //    }
                //}

                //if (TxtItemName.Text != "")
                //{
                //    TxtOperatorName.Focus();
            
                //}

        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtProdDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtProdDt);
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

        private void DTP10_Leave(object sender, EventArgs e)
        {

        }

        private void TxtProdDt_Leave(object sender, EventArgs e)
        {
          
        }

        private void DTP10_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtProdDt_Enter(object sender, EventArgs e)
        {
         
        }

        private void DTP10_ValueChanged_1(object sender, EventArgs e)
        {
            TxtProdDt.Text = Convert.ToDateTime(DTP10.Text).ToString("dd/MM/yyyy");
        }

        private void TxtAccQty_KeyDown(object sender, KeyEventArgs e)
        {
            
        }
        private void groupBox5_Leave(object sender, EventArgs e)
        {

        }

        private void TxtRejQty_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(TxtRejQty.Text) > 0)
            {
                TxtRejQty.BackColor = Color.Red;
            }
            else
            {
                TxtRejQty.BackColor = Color.White;
            }
        }


        private void FillJobGrid()
        {
            DataTable DTPart = new DataTable();
            DataTable DtDataStk = new DataTable();
            SqlConnection SqlCon;

            double ActQty = 0, ExpQty = 0, StockQty = 0, Norms=0,OldQty=0;
            double BomRevisionNo=0;
             
            string SubJobCardno, RCode, StrSql;
            int OpNo=0;

            string DuyalFlag = "";
            string CurrentCategory = "", AltOpCode="";

            try
            {

                if (Cmbjobcardtype.Text == "General")
                {


                    DuyalFlag = SW.SWGet_Name("DuyalOperation", "Tbl_Itemhd", "ItemCode", TxtItemCode.Text);
                    CurrentCategory = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", "");

                    OpNo = Convert.ToInt16(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", ""));
                    int PrevOPNo = OpNo - 10;
                Repeat:
                    RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                    string OpType = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", "");
                    AltOpCode = Convert.ToString(SW.SWGetTblFld("AltOpCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));


                    if (OpType == "Secondary")
                    {
                        PrevOPNo = PrevOPNo - 10;
                        goto Repeat;
                    }

                    if (DuyalFlag == "1" && AltOpCode != "" && CurrentCategory == "Alternate")
                    {
                        PrevOPNo = PrevOPNo - 10;
                        goto Repeat;
                    }

                    if (OpType == "Alternate")
                    {
                        string BinExists = SW.SWGet_NameTwo("BarCode", "ViwDuyalBins", "BarCode", TxtBinNo.Text, "RetItemCode", RCode.ToString());
                        if (BinExists == "")
                        {
                            PrevOPNo = PrevOPNo - 10;
                        }

                        RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                    }


                    DataTable dt = new DataTable();
                    dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", "SBinStock");
                    if (dt.Rows.Count > 0)
                    {
                        StockQty = Convert.ToDouble(dt.Rows[0]["Quantity"].ToString());

                    }
                    else
                    {
                        StockQty = 0;
                    }

                    TxtStkQty.Text = StockQty.ToString();

                    if (Convert.ToDouble(TxtPrdQty.Text) > StockQty)
                    {
                        MessageBox.Show("Available Stock Is :" + StockQty.ToString(), SW.strCompanyName);
                        TxtPrdQty.Text = "0";
                        Count = 1;
                        return;

                    }


                    SqlConnection con;
                    DataTable DtDataBom = new DataTable();
                    DataTable DtDataSubBom = new DataTable();
                    SqlDataReader dr;


                    BomRevisionNo = Convert.ToDouble(SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", TxtJobCardNo.Text));



                    if (SW.ChkRepeatDataTwoNew("Tbl_FlowProcessAssem", "ItemCode", TxtItemCode.Text, "OpCode", TxtOperatorCode.Text) == false)
                    {
                        DtDataBom = BL.PrdEntryBomSelect("SubAssembly", TxtItemCode.Text, TxtOperatorCode.Text,"");
                    }

                    for (int i = 0; i < DtDataBom.Rows.Count; i++)
                    {
                        String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                        String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);


                        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomRev", "PartCode", FgCode, "MaterialCode", BMatCode, "RevNo", BomRevisionNo.ToString()));
                        if (Norms == 0)
                        {
                            Norms = 1;
                        }

                        ExpQty = Convert.ToDouble(TxtPrdQty.Text) * Norms;




                        string SubStores = SW.SWGet_Name("ChkIsssue", "Tbl_Itemhd", "ItemCode", BMatCode);


                        string JobCardNo = TxtJobCardNo.Text;
                        con = SW.SwotConnection();
                        con.Open();

                        if (SubStores == "1")
                        {
                            StrSql = "Select Sum(IssueQty) Qty from Tbl_ItemIssueStock where LocationCode='" + TxtLocCode.Text + "' and JobCardNo='Sub Stores' and FgItemCode='Sub Stores' and ItemCode='" + BMatCode + "'";
                        }
                        else
                        {
                            StrSql = "Select Sum(IssueQty) Qty from Tbl_ItemIssueStock where LocationCode='" + TxtLocCode.Text + "' and JobCardNo='" + JobCardNo + "' and FgItemCode='" + FgCode + "' and ItemCode='" + BMatCode + "'";
                        }

                        cmd = new SqlCommand(StrSql, con);
                        dr = cmd.ExecuteReader();
                        StockQty = 0;
                        if (dr.Read())
                        {
                            if (dr["Qty"] == DBNull.Value || dr["Qty"].ToString() == "")
                            {
                                StockQty = 0;
                            }
                            else
                            {
                                StockQty = Convert.ToDouble(dr["Qty"].ToString());
                            }
                        }

                        dr.Close();
                        con.Close();




                        con.Open();
                        StrSql = "Select  PrdQty from Tbl_PrdEntJob where  ProductionNo='" + TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text + "' ";
                        cmd = new SqlCommand(StrSql, con);
                        dr = cmd.ExecuteReader();

                        if (dr.Read())
                        {
                            if (dr["PrdQty"] == DBNull.Value || dr["PrdQty"].ToString() == "")
                            {
                                OldQty = 0;
                            }
                            else
                            {
                                OldQty = Convert.ToDouble(dr["PrdQty"].ToString());
                                OldQty = OldQty * Norms;
                            }
                        }
                        dr.Close();
                        con.Close();

                        ActQty = (StockQty + OldQty) / Norms;
                        SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty,SystemIP)values('" + TxtJobCardNo.Text + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(ExpQty, 4) + "," + SW.STRndFormatNo((StockQty + OldQty), 4) + ",'" + MdlAuto.SystemIP + "' )");
                        if (Count == 0)
                        {

                            if (SW.STRndFormatNo(ExpQty, 4) > SW.STRndFormatNo((Convert.ToDouble(StockQty + OldQty)), 4))
                            {
                                TxtPrdQty.Text = "0";
                                TxtAccQty.Text = "0";
                                Count = 1;

                            }
                            else
                            {

                            }

                        }


                    }

                    if (Count == 1)
                    {
                        groupBox1.Visible = false;
                        GrpPopup.Visible = true;
                        GrpPopup.BringToFront();
                        DataTable DtPopup = new DataTable();
                        DtPopup = BL.PrdEntryStkChk("PopupNew", TxtLocCode.Text, "", "", "", "", "");
                        GridPopup.DataSource = DtPopup;
                        SW.SWRowHeaderNocomp(GridPopup);
                        GridPopup.AutoSizeCols();
                    }

                    con = SW.SwotConnection();
                    con.Open();
                    StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where JobCardNo='" + TxtJobCardNo.Text + "' and SystemIP='" + MdlAuto.SystemIP + "'  Group by JobCardNo,FgCode ";
                    cmd = new SqlCommand(StrSql, con);
                    dr = cmd.ExecuteReader();

                    if (dr.Read())
                    {
                        if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                        {
                            TxtStkQty.Text = "0";
                        }
                        else
                        {
                            /// TxtStkQty.Text = dr["MinQty"].ToString();

                        }
                    }
                    dr.Close();
                    con.Close();

                    SW.SWExecuteQuery("Delete from  Tbl_AssMinQty where SystemIP='" + MdlAuto.SystemIP + "' ");

                    if (Convert.ToDouble(TxtPrdQty.Text) > Convert.ToDouble(TxtStkQty.Text))
                    {
                        //  MessageBox.Show("Available Stock Is :" + TxtStkQty.Text , SW.strCompanyName);
                        TxtPrdQty.Text = "0";
                        return;
                    }


                }
                else if (Cmbjobcardtype.Text == "Rework")
                {

                    RCode = "";
                    int opno = 0;

                    opno = Convert.ToInt16(SW.SWGetTblFld("OpNo", "ViwRWJCProcess", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "RWJcNo", TxtJobCardNo.Text));
                    string StockFlag = "";
                    if (opno == 10)
                    {
                        StockFlag = "ReworkStockType";
                        RCode = TxtItemCode.Text;
                    }
                    else
                    {
                        StockFlag = "PartStockType";
                        int PrevOPNo = opno - 10;
                        RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "ViwRWJCProcess", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "RWJcNo", TxtJobCardNo.Text));
                    }

                    dt.Rows.Clear();
                    dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", StockFlag);
                    if (dt.Rows.Count > 0)
                    {
                        TxtStkQty.Text = dt.Rows[0]["Quantity"].ToString();

                    }
                    else
                    {
                        TxtStkQty.Text = "0";
                    }

                    if (Convert.ToDouble(TxtPrdQty.Text) > Convert.ToDouble(TxtStkQty.Text))
                    {
                        //MessageBox.Show("Available Stock Is :" + TxtStkQty.Text , SW.strCompanyName);
                        TxtPrdQty.Text = "0";
                        return;
                    }

                }
                    

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPopUpClose_Click(object sender, EventArgs e)
        {
            GrpPopup.Visible = false;
            groupBox1.Visible = true;
            groupBox6.Visible = true;
            groupBox1.BringToFront();
            groupBox6.BringToFront();
        }


        private void ShitDetails()
        {

            //////if (new TimeSpan(06, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(14, 00, 0) >= DateTime.Now.TimeOfDay)
            //////{
            //////    CmbShift.Text = "Shift I";
            //////}
            //////else if (new TimeSpan(14, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(22, 00, 0) >= DateTime.Now.TimeOfDay)
            //////{
            //////    CmbShift.Text = "Shift II";
            //////}
            //////else
            //////{
            //////    CmbShift.Text = "Shift III";
            //////}            
        
        }

        private void TxtBinNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtBinNo_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void BtnPRocess_Click(object sender, EventArgs e)
        {
            FillProcessDEtails();
        }

        private void BtnMacScanner_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Machine");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                FrmV.ShowDialog(this);
                 
            }
        }

        private void CmbShift_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnBinWiseStock_Click(object sender, EventArgs e)
        {
            //if (txtBinHistory.Text != "")
            //{

            //    FrmStockMaintainDetails BinStock = new FrmStockMaintainDetails();
            //    BinStock.BinWiseStock(txtBinHistory.Text);
            //    BinStock.Show();
            //}
        }

        private void txtBinHistory_KeyDown(object sender, KeyEventArgs e)
        {
            //if (e.KeyCode == Keys.Enter && txtBinHistory.Text != "")
            //{
            //    if (txtBinHistory.Text != "")
            //    {
            //        FrmStockMaintainDetails BinStock = new FrmStockMaintainDetails();
            //        BinStock.BinWiseStock(txtBinHistory.Text);
            //        BinStock.Show();
            //    }
            //}
        }

        private void TxtProdDt_TextChanged(object sender, EventArgs e)
        {

            //if (TxtProdDt.Text.Length == 10)
            //{

            //    if (TxtProdDt.Text != "")
            //    {
            //        if (SW.EntryDtChkGrt("Production Date", Convert.ToDateTime(SW.SWDateNow()), Convert.ToDateTime(TxtProdDt.Text), "Current Date") == false)
            //        {
            //            TxtProdDt.Clear();

            //        }
            //    }

            //    if (TxtProdDt.Text != "")
            //    {
            //        if (SW.EntryDtChkPrevLess("Production Date", Convert.ToDateTime(SW.SWDateNowPrevious()), Convert.ToDateTime(TxtProdDt.Text), "Current Date") == false)
            //        {
            //            TxtProdDt.Clear();

            //        }
            //    }
            //}

        }

        private void Cmbjobcardtype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void Cmbjobcardtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtItemCode.Text = "";
            TxtItemName.Text = "";
            TxtBinNo.Text = "";
            TxtJobCardNo.Text = "";
            TxtOperatorCode.Text = "";
            TxtOperatorName.Text = "";
            TxtPrdQty.Text = "0";
            TxtAccQty.Text = "0";

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    Callsearch("BinNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtOperatorName.Focus();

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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("BinNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtOperatorName.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }

                    e.Handled = true;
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void CmbShift_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                CmbShift.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectShiftMaster("", "Fill");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["ShiftName"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbShift.Items.Add(StrGradeName);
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

        private void CmbShift_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtStartTime_Enter(object sender, EventArgs e)
        {

            if (TxtStartTime.Text == "HH:MM")
            {
                TxtStartTime.Text = "";
                TxtStartTime.ForeColor = Color.Gray;
            }
        }

        private void TxtStartTime_Leave(object sender, EventArgs e)
        {
           
                if (TxtStartTime.Text.Length == 0)
                {
                    TxtStartTime.Text = "HH:MM";
                    TxtStartTime.ForeColor = Color.Gray;
                }
            
        }

        private void TxtEndTime_Enter(object sender, EventArgs e)
        {
            if (TxtEndTime.Text == "HH:MM")
            {
                TxtEndTime.Text = "";
                TxtEndTime.ForeColor = Color.Gray;
            }
        }

        private void GrdRw_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRw.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("RewReason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRw, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRw.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RewReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String MachineCode, JobCardNo, RetItemCode;
                     MachineCode = Convert.ToString(TxtMacCode.Text);
                     JobCardNo = Convert.ToString(TxtJobCardNo.Text);
                    //RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    RewReasonDataDelF2(DtData4, MachineCode, JobCardNo);
                    SW.STRowDelete(GrdRw);
                }
                SW.SWRowHeaderNo(GrdRw);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void RewReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocCode.Text) + Convert.ToString(TxtProdno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo 
                            & (DtData4.Rows[j - 1]["MachineCode"].ToString() == MachineCode) 
                            & (DtData4.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) 
                           ))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
                        }
                        j -= 1;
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

        private void GrdRw_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdRw.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RewReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void RewReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(TxtMacCode.Text);
                        string JobCardNo = Convert.ToString(TxtJobCardNo.Text);
                        if ((DtData4.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo 
                            & (DtData4.Rows[j - 1]["MachineCode"].ToString() == MachineCode) 
                            & (DtData4.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) 
                           ))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
                        }
                        j -= 1;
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
        private void RejReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                         string MachineCode = Convert.ToString(TxtMacCode.Text);
                        string JobCardNo = Convert.ToString(TxtJobCardNo.Text);
                        if ((DtData5.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo
                            & (DtData5.Rows[j - 1]["MachineCode"].ToString() == MachineCode)
                            & (DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) 
                           ))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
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
        public void DataTable_RewReason()
        {
            try
            {
                string com = TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text;

                RewReasonDataDel(DtData4);
                for (int i = 0; i < GrdRw.RowCount - 1; i++)
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["ProductionNo"] = Convert.ToString(com);
                    DRow4["MachineCode"] = Convert.ToString(TxtMacCode.Text);
                    DRow4["JobCardNo"] = Convert.ToString(TxtJobCardNo.Text);
                    DRow4["PartNo"] = Convert.ToString(TxtItemCode.Text);
                    DRow4["ReasonCode"] = Convert.ToString(GrdRw.Rows[i].Cells[0].Value);
                    DRow4["ReasonName"] = Convert.ToString(GrdRw.Rows[i].Cells[1].Value);
                    DRow4["Quantity"] = Convert.ToString(GrdRw.Rows[i].Cells[2].Value);
                    DRow4["SINO"] = Convert.ToInt16(i + 1);
                    DRow4["RowNo"] = Convert.ToInt16(GrdRw.CurrentCell.RowIndex + 1);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DataTable_RejReason()
        {
            try
            {
                string com = TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text;
                RejReasonDataDel(DtData5);

                for (int i = 0; i < GrdRej.RowCount - 1; i++)
                {
                    DRow5 = DtData5.NewRow();
                    DRow5["ProductionNo"] = Convert.ToString(com);
                    DRow5["MachineCode"] = Convert.ToString(TxtMacCode.Text);
                    DRow5["JobCardNo"] = Convert.ToString(TxtJobCardNo.Text);
                    DRow5["PartNo"] = Convert.ToString(TxtItemCode.Text);
                    DRow5["ReasonCode"] = Convert.ToString(GrdRej.Rows[i].Cells[0].Value);
                    DRow5["ReasonName"] = Convert.ToString(GrdRej.Rows[i].Cells[1].Value);
                    DRow5["Quantity"] = Convert.ToString(GrdRej.Rows[i].Cells[2].Value);
                    DRow5["Type"] = Convert.ToString(GrdRej.Rows[i].Cells[3].Value);
                    DRow5["SINO"] = Convert.ToInt16(i + 1);
                    DRow5["RowNo"] = Convert.ToInt16(GrdRej.CurrentCell.RowIndex + 1);
                    DtData5.Rows.Add(DRow5);
                    DtAllocate5 = DtData5;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnrwsave_Click(object sender, EventArgs e)
        {
            try
            {
                Double RewQty = Convert.ToDouble(TxtRwQty.Text);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdRw.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdRw.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRw.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRw.Rows[i].Cells[2].Value = 0.00;
                        GrdRw.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdRw.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                }
                if (RewQty == a)
                {

                    DataTable_RewReason();
                    GrpRwReason.Visible = false;
                    GrpRwReason.SendToBack();
                   
                }
                else
                {
                    MessageBox.Show("Check the Rework Quantity::" + RewQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdRw.CurrentRow.Cells[2].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnRwCancel_Click(object sender, EventArgs e)
        {
            GrdRw.Rows.Clear();
            GrpRwReason.Visible = false;
            GrpRwReason.SendToBack();
        }
        private void FillRewReasonGrid(DataTable DataTab, string st)
        {
            try
            {
              
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData4")
                    {
                        GrdRw.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["ProductionNo"].ToString() == TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text.Trim()) 
                                & (DtData4.Rows[inti]["MachineCode"].ToString() ==    Convert.ToString(TxtMacCode.Text))
                                & (DtData4.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(TxtJobCardNo.Text))
                                & (DtData4.Rows[inti]["PartNo"].ToString() == Convert.ToString(TxtItemCode.Text)) 
                                )
                            {
                                GrdRw.Rows.Add();
                                GrdRw.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRw.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRw.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                intr += 1;
                            }
                        }
                    }
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillRejReasonGrid(DataTable DataTab, string st)
        {
            try
            {
              
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdRej.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData5.Rows[inti]["ProductionNo"].ToString() == TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text.Trim()) 
                                & (DtData5.Rows[inti]["MachineCode"].ToString() ==
                                Convert.ToString(TxtMacCode.Text)) &
                                (DtData5.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(TxtJobCardNo.Text))
                                & (DtData5.Rows[inti]["PartNo"].ToString() == Convert.ToString(TxtItemCode.Text))
                            )
                            {
                                GrdRej.Rows.Add();
                                GrdRej.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRej.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRej.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                GrdRej.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Type"].ToString();
                                intr += 1;
                            }
                        }
                    }
                

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCondQtyReason_Click(object sender, EventArgs e)
        {
            TxtInnProdNo.Text = TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text;
            TxtInnProdDate.Text = TxtProdDt.Text;
            TxtInnRwQty.Text = Convert.ToString(TxtRwQty.Text);
            GrpRwReason.Visible = true;
            GrpRwReason.BringToFront();
           
            if (DtData4.Rows.Count >= 1)
            {
                FillRewReasonGrid(DtData4, "DtData4");
            }
           // MainVisibleStatus("Disable", this);  
        }

        private void BtnRejOk_Click(object sender, EventArgs e)
        {

            try
            {
                Double RejQty = Convert.ToDouble(TxtRejQty.Text);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdRej.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRej.Rows[i].Cells[2].Value = 0.00;
                        GrdRej.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdRej.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                }
                if (RejQty == a)
                {
                    DataTable_RejReason();
                    GrpRejReason.Visible = false;
                    GrpRejReason.SendToBack();
           
                }
                else
                {
                    MessageBox.Show("Check the Rejection Quantity::" + RejQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdRej.CurrentRow.Cells[2].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnRejCancel_Click(object sender, EventArgs e)
        {
            try
            {
            
                GrpRejReason.Visible = false;
                GrdRej.Rows.Clear();
                GrpRejReason.SendToBack();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void button2_Click(object sender, EventArgs e)
        {
            TxtinnerRejprod.Text = TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text;
            TxtProdDate.Text = TxtProdDt.Text;
            TxtInnRejQty.Text = Convert.ToString(TxtRejQty.Text);
            GrpRejReason.Visible = true;
            GrpRejReason.BringToFront();


            //GrpRejReason.Width = 550;
            //GrpRejReason.Height = 350;
            //GrpRejReason.Left = (this.Width / 2) - (GrpRejReason.Width / 2);
            //GrpRejReason.Top = (this.Height / 3) - (GrpRejReason.Height / 3);

            if (DtData5.Rows.Count >= 1)
            {
                FillRejReasonGrid(DtData5, "DtData5");
            }
            //GrpRejReason.Visible = false;
            //GrdRej.Rows.Clear();
            //GrpRejReason.SendToBack();
                
        }

        private void GrdRej_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("RejReason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRej, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRej.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RejReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CNCProdEntryNew");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String MachineCode, JobCardNo, RetItemCode;
                    MachineCode = Convert.ToString(TxtMacCode.Text);
                    JobCardNo = Convert.ToString(TxtJobCardNo.Text);
                    //RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    RejReasonDataDelF2(DtData4, MachineCode, JobCardNo);
              
                    SW.STRowDelete(GrdRej);
                }
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void RejReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo)
        {
            try
            {
                string VntSchNo = TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text;
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo &
                            (DtData5.Rows[j - 1]["MachineCode"].ToString() == MachineCode) 
                            & (DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) 
                            ))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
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
        private void GrdRej_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void GrdRej_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    LblRejHelp.Visible = true;
                }
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }

                if (Convert.ToString(GrdRej.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }
                LblRejHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void FillToolGrid(DataTable DataTab, string st)
        {
            try
            {
                
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData7")
                    {
                        GrdTool.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        double z = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData7.Rows[inti]["ProductionNo"].ToString() == 
                                TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text.Trim())
                                & (DtData7.Rows[inti]["MachineCode"].ToString() ==
                                Convert.ToString(TxtMacCode.Text)) 
                                & (DtData7.Rows[inti]["JobCardNo"].ToString() ==
                                Convert.ToString(TxtJobCardNo.Text)) 
                                & (DtData7.Rows[inti]["ItemCode"].ToString() ==
                                Convert.ToString(TxtItemCode.Text)))
                            {
                                GrdTool.Rows.Add();
                                GrdTool.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ToolCode"].ToString();
                                GrdTool.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ToolName"].ToString();
                                GrdTool.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ToolLife"].ToString();
                                intr += 1;
                            }
                        }
                        //TxtBinTotalQty.Text = z.ToString();
                        SW.SWRowHeaderNo(GrdTool);
                    }
                

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DataTable_Tool()
        {
            try
            {
                string com = TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text;
                ToolDataDel(DtData7);

                for (int i = 0; i < GrdTool.RowCount - 1; i++)
                {
                    DRow7 = DtData7.NewRow();
                    DRow7["ProductionNo"] = Convert.ToString(com);
                    DRow7["MachineCode"] = Convert.ToString(TxtMacCode.Text);
                    DRow7["JobCardNo"] = Convert.ToString(TxtJobCardNo.Text);
                    DRow7["ItemCode"] = Convert.ToString(TxtRetItemCode.Text);

                    DRow7["ToolCode"] = Convert.ToString(GrdTool.Rows[i].Cells[0].Value);
                    DRow7["ToolName"] = Convert.ToString(GrdTool.Rows[i].Cells[1].Value);
                    DRow7["ToolLife"] = Convert.ToString(GrdTool.Rows[i].Cells[2].Value);
                    DRow7["SINO"] = Convert.ToInt16(i + 1);
                    DRow7["RowNo"] = Convert.ToInt16(GrdTool.CurrentCell.RowIndex + 1);
                    DtData7.Rows.Add(DRow7);
                    DtAllocate7 = DtData7;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ToolDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text;
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(TxtMacCode.Text);
                        string JobCardNo = Convert.ToString(TxtJobCardNo.Text);
                        string RetItemCode = Convert.ToString(TxtRetItemCode.Text);
                        if ((DtData7.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & 
                            (DtData7.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & 
                            (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & 
                            (DtData7.Rows[j - 1]["ItemCode"].ToString() == RetItemCode)))
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        j -= 1;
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
        private void button3_Click(object sender, EventArgs e)
        {
            TxtToolPrdNo.Text = TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text;
            TxtToolPrdDate.Text = TxtProdDt.Text;
            TxtToolItemCode.Text = Convert.ToString(TxtItemCode.Text);
            TxtToolItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtToolItemCode.Text);
            TxtToolJobCardNo.Text = Convert.ToString(TxtJobCardNo.Text);
            TxtToolQty.Text = Convert.ToString(TxtPrdQty.Text);
           
            GrpTool.Visible = true;
            GrpTool.BringToFront();

            if (DtData7.Rows.Count >= 1)
            {
                FillToolGrid(DtData7, "DtData7");
            }
            else
            {
                GrdTool.Rows.Clear();
                DataTable D = new DataTable();
                D = BL.PrdEntrySelect("Tool", "", "", "", "", Convert.ToString(TxtRetItemCode.Text), Convert.ToString(TxtJobCardNo.Text));
                if (D.Rows.Count > 0)
                {
                    for (int i = 0; i < D.Rows.Count; i++)
                    {
                        GrdTool.Rows.Add();
                        GrdTool.Rows[i].Cells[0].Value = D.Rows[i]["ToolCode"].ToString();
                        GrdTool.Rows[i].Cells[1].Value = D.Rows[i]["ToolName"].ToString();
                        GrdTool.Rows[i].Cells[2].Value = D.Rows[i]["ToolLife"].ToString();
                    }
                    SW.SWRowHeaderNo(GrdTool);
                }

            }
            //MainVisibleStatus("Disable", this);
        }

        private void GrdTool_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdTool_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void GrdTool_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void BtnToolCancel_Click(object sender, EventArgs e)
        {
            GrpTool.Visible = false;
            GrdTool.Rows.Clear();
            GrpTool.SendToBack();
        }
        
        private void BtnToolOk_Click(object sender, EventArgs e)
        {
            DataTable_Tool();
            GrpTool.Visible = false;
            GrdTool.Rows.Clear();
            GrpTool.SendToBack();
            
        }

        private void TxtTotalSqm_Leave(object sender, EventArgs e)
        {
            if (TxtTotalBead.Text != "")
            {
                groupBox7.Visible = true;
                
            }
        }

        private void TxtTotalBead_Leave(object sender, EventArgs e)
        {
            if (TxtTotalBead.Text != "")
            {
                groupBox7.Visible = true;
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            double a = 0.0;
            double b = Convert.ToDouble(TxtTotalSqm.Text);
            for (int i = 0; i < PrdEntProcess.Rows.Count - 1; i++)
            {
                double qty = Convert.ToDouble(PrdEntProcess.Rows[i].Cells[4].Value);
                a = a + qty;
            }

            if (b == a)
            {
                MessageBox.Show("Process Completed");
                CmpStatus.Text = "Completed";
            }
            else if (b < a)
            {
                MessageBox.Show("TotalSqM Qty Should not be Greater than SqM");
                return;
            }
            else
            {
                CmpStatus.Text = "InProcess";
            }
            DataTable_Reason();
            groupBox7.Visible = false;

        }

        private void button4_Click(object sender, EventArgs e)
        {
            groupBox7.Visible = false;
        }

        private DataTable loaddata()
        {
            SqlDataAdapter adapter = new SqlDataAdapter();
            SqlCommand cmd;
            DataSet ds = new DataSet();

            String sql = "Select * from Tbl_Shift";
            cmd = new SqlCommand(sql, con);

            adapter.SelectCommand = cmd;
            adapter.Fill(ds);

            dt = ds.Tables[0];
            return dt;
        }

        private void PrdEntProcess_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                Double StkQty = 0;
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(PrdEntProcess, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (PrdEntProcess.RowCount > 1)
                    {
                        SW.STRowDelete(PrdEntProcess);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    PrdEntProcess.Rows.Insert(PrdEntProcess.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(PrdEntProcess);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DataTable_Reason()
        {
            try
            {
                string com = TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text; ;
                ReasonDataDel(DtData1);

                for (int i = 0; i < PrdEntProcess.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["ProductionNo"] = Convert.ToString(com);
                    DRow1["Date"] = Convert.ToString(PrdEntProcess.Rows[i].Cells[0].Value);
                    DRow1["PlateNo"] = Convert.ToString(PrdEntProcess.Rows[i].Cells[1].Value);
                    DRow1["Shift"] = Convert.ToString(PrdEntProcess.Rows[i].Cells[2].Value);
                    DRow1["Bead"] = Convert.ToString(PrdEntProcess.Rows[i].Cells[3].Value);
                    DRow1["SqM"] = Convert.ToString(PrdEntProcess.Rows[i].Cells[4].Value);
                    DRow1["Torch"] = Convert.ToString(PrdEntProcess.Rows[i].Cells[5].Value);
                    DRow1["DownTime"] = Convert.ToString(PrdEntProcess.Rows[i].Cells[6].Value);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
               // int CurrentRow = FlexPackingSlipNew.Row;
                VntSchNo = Convert.ToString(TxtLocCode.Text) + Convert.ToString(TxtProdno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string MachineCode = Convert.ToString(FlexPackingSlipNew[CurrentRow, 1]);
                        if ((DtData1.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo )) //& (DtData1.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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

        public void DisplayCost(String ProductionNo, String Type)
        {
            try
            {
                DtData1 = BL.SelectProdEntryNew(ProductionNo, "", "", "", "", "", Type);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String ProductionNo, String Type)
        {
            try
            {
               
                DtData1 = BL.SelectProdEntryNew(ProductionNo, "", "", "", "", "", Type);
                int row = DtData1.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        PrdEntProcess.Rows.Add();
                        PrdEntProcess.Rows[i].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["Date"].ToString()).ToString("dd/MM/yyyy");
                        PrdEntProcess.Rows[i].Cells[1].Value = DtData1.Rows[i]["PlateNo"].ToString();
                        PrdEntProcess.Rows[i].Cells[2].Value = DtData1.Rows[i]["Shift"].ToString();
                        PrdEntProcess.Rows[i].Cells[3].Value = DtData1.Rows[i]["Bead"].ToString();
                        PrdEntProcess.Rows[i].Cells[4].Value = DtData1.Rows[i]["SqM"].ToString();
                        PrdEntProcess.Rows[i].Cells[5].Value = DtData1.Rows[i]["Torch"].ToString();
                        PrdEntProcess.Rows[i].Cells[6].Value = DtData1.Rows[i]["DownTime"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccQty_MouseClick(object sender, MouseEventArgs e)
        {
            if (CmpStatus.Text == "Complete")
                TxtAccQty.Text = TxtPrdQty.Text;
        }

    }
}
