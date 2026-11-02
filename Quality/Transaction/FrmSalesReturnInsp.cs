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

namespace SWOT_MFG
{
    public partial class FrmSalesReturnInsp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SWNEW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable Dt2;
        DataRow DRow2;
        DataRow DRowSl;
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocateSl = new DataTable();

        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();

        DataRow DRowRework;
        DataRow DRowAcpt;
        DataRow DRowScrap;
        DataRow DRowCondAcpt;
        DataTable DTReworkData = new DataTable();
        DataTable DTAcptData = new DataTable();
        DataTable DTCondAcptData = new DataTable();
        DataTable DTReworkAllocate = new DataTable();
        DataTable DTAcptAllocate = new DataTable();
        DataTable DTCondAcptAllocate = new DataTable();
        DataTable DTScrapData = new DataTable();
        DataTable DTScrapAllocate = new DataTable();
        DataTable dtSl = new DataTable();

        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmSalesReturnInsp()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            txtItem1.ForeColor = Color.Gray;
            txtItem1.Text = "Press F1 For Help";
            this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
            this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
            txtSupplier1.ForeColor = Color.Gray;
            txtSupplier1.Text = "Press F1 For Help";
            this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
            this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
            TxtInsp1.ForeColor = Color.Gray;
            TxtInsp1.Text = "Press F1 For Help";
            this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
            this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
            txtGrn1.ForeColor = Color.Gray;
            txtGrn1.Text = "Press F1 For Help";
            this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
            this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
            txtLocation1.ForeColor = Color.Gray;
            txtLocation1.Text = "Press F1 For Help";
            this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
            this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
           
          
        }

        private void FrmSalesReturnInsp_Load(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
                CodeGen();
                SW.SWGridColor(GrdPndGRN);
                SW.SWGridColor(GrdSaleRetInsp);
                SW.SWGridColor(GrdRejReason);
                SW.SWGridColor(GrdRecp1);
                SW.SWGridColor(GrdAcceptReason);
                SW.SWGridColor(GrdCondReason);
                SW.SWGridColor(GrdReworkReason);
                SW.SWRowHeaderNo(GrdSaleRetInsp);
                SW.SWRowHeaderNo(GrdRejReason);
                SW.SWRowHeaderNo(GrdRecp1);
                SW.SWRowHeaderNo(GrdPndGRN);
                SW.SWRowHeaderNo(GrdAcceptReason);
                SW.SWRowHeaderNo(GrdCondReason);
                SW.SWRowHeaderNo(GrdReworkReason);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";

                SW.SetFunctionalrights("Quality", "Sales Return Inspection");

                SW.SWFormButtonStatus(this, "");
                SW.SWRowHeaderNo(GrdGrnSlMain);
                SW.SWGridColor(GrdGrnSlMain);
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                TxtInspBy.Text = MdlAuto.StrUserName;
                digit();
                //FillGrid1();
                chkRetGrn.Enabled =true;

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                   

                Dt2 = new DataTable();
                Dt2.Columns.Add("InspNo", typeof(String));
                Dt2.Columns.Add("Charact", typeof(String));
                Dt2.Columns.Add("Parameter", typeof(String));
                Dt2.Columns.Add("TolMin", typeof(String));
                Dt2.Columns.Add("TOLMax", typeof(String));
                Dt2.Columns.Add("M1", typeof(String));
                Dt2.Columns.Add("M2", typeof(String));
                Dt2.Columns.Add("M3", typeof(String));
                Dt2.Columns.Add("M4", typeof(String));
                Dt2.Columns.Add("M5", typeof(String));
                Dt2.Columns.Add("M6", typeof(String));
                Dt2.Columns.Add("M7", typeof(String));
                Dt2.Columns.Add("M8", typeof(String));
                Dt2.Columns.Add("M9", typeof(String));
                Dt2.Columns.Add("M10", typeof(String));
                Dt2.Columns.Add("Deviation", typeof(String));
                Dt2.Columns.Add("NCRNo", typeof(String));
                Dt2.Columns.Add("Remarks", typeof(String));
                Dt2.Columns.Add("slno", typeof(int));
                Dt2.Columns.Add("Method", typeof(String));

                DtData1.Columns.Add(new DataColumn("INSPNO", typeof(String)));
                DtData1.Columns.Add(new DataColumn("REASONCODE", typeof(String)));
                DtData1.Columns.Add(new DataColumn("QTY", typeof(String)));
                DtData1.Columns.Add(new DataColumn("OPCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("OPName", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TobeProduceTo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("VendorCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SLNO", typeof(int)));

                DTAcptData.Columns.Add(new DataColumn("AcptINSPNO", typeof(String)));
                DTAcptData.Columns.Add(new DataColumn("AcptREASONCODE", typeof(String)));
                DTAcptData.Columns.Add(new DataColumn("AcptQTY", typeof(String)));
                DTAcptData.Columns.Add(new DataColumn("AcptSLNO", typeof(int)));


                DTScrapData.Columns.Add(new DataColumn("ScrapINSPNO", typeof(String)));
                DTScrapData.Columns.Add(new DataColumn("ScrapREASONCODE", typeof(String)));
                DTScrapData.Columns.Add(new DataColumn("ScrapQTY", typeof(String)));
                DTScrapData.Columns.Add(new DataColumn("ScrapSLNO", typeof(int)));

                DTCondAcptData.Columns.Add(new DataColumn("CondAcptINSPNO", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptREASONCODE", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptQTY", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptSLNO", typeof(int)));

                DTReworkData.Columns.Add(new DataColumn("ReworkINSPNO", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("OPCode", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("OPName", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkREASONCODE", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkQTY", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkSLNO", typeof(int)));
                DTReworkData.Columns.Add(new DataColumn("TobeProduceTo", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("VendorCode", typeof(String)));

                dtSl.Columns.Add(new DataColumn("MfgLocationCode", typeof(String)));
                dtSl.Columns.Add(new DataColumn("BatchNo", typeof(String)));
                dtSl.Columns.Add(new DataColumn("SerialNo", typeof(String)));
                dtSl.Columns.Add(new DataColumn("BSlNo", typeof(String)));
                dtSl.Columns.Add(new DataColumn("TotalAcceptedQty", typeof(String)));
                dtSl.Columns.Add(new DataColumn("TotalRejQty", typeof(String)));
                dtSl.Columns.Add(new DataColumn("InspNo", typeof(String)));
                dtSl.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                dtSl.Columns.Add(new DataColumn("Accepted", typeof(String)));
                dtSl.Columns.Add(new DataColumn("Rejected", typeof(String)));
                dtSl.Columns.Add(new DataColumn("ConditionalAccepted", typeof(String)));
                dtSl.Columns.Add(new DataColumn("Rework", typeof(String)));
                dtSl.Columns.Add(new DataColumn("Scrap", typeof(String)));         
                dtSl.Columns.Add(new DataColumn("TotalCondiAcptQty", typeof(String)));
                dtSl.Columns.Add(new DataColumn("TotalReworkQty", typeof(String)));
                dtSl.Columns.Add(new DataColumn("SLNO", typeof(int)));
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmSalesReturnInsp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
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
                String Flagtype = "";
                if (StrAction == "Save")
                {
                    Flagtype = "Insert";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Update")
                {
                    Flagtype = "Update";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Delete")
                {
                    Flagtype = "Delete";
                    InsertTable(Flagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode1("SalesReturnInspHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text ="SRI"+""+  Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtInspDate.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtInspDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtInspDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        chkRetGrn.Enabled = true;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        protected void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode1("SalesReturnInspHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text = "SRI" + "" + Convert.ToString(string.Format("{0:D5}", _intIncNo));

                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void digit()
        {
            try
            {
                if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
                if (TxtInspQty.Text == "") TxtInspQty.Text = "0";
                if (TxtAccQty.Text == "") TxtAccQty.Text = "0";
                if (TxtCondAcptQty.Text == "") TxtCondAcptQty.Text = "0";
                if (TxtPendingGrn.Text == "") TxtPendingGrn.Text = "0";
                if (TxtReworkQty.Text == "") TxtReworkQty.Text = "0";
                if (TxtReturnParty.Text == "") TxtReturnParty.Text = "0";
                if (TxtScrub.Text == "") TxtScrub.Text = "0";
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(String Flagtype)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGenNew();
                }
                DataTable DtData2 = new DataTable();
                DataTable DtData3 = new DataTable();
                DataTable DtData4 = new DataTable();
                String com = TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text;
                DataRow DRow = null;
                DataRow DRow1 = null;
                DataRow DRow2 = null;
                DataRow DRow3 = null;

                DtData2.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BatchPreFix", typeof(string)));
                DtData2.Columns.Add(new DataColumn("StartingNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("EndingNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtData3.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BatchNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BatchQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SerialNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BSlNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtData4.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("MainItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("GridItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ShortageQty", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtAllocate.Rows.Clear();
                DtAllocate2.Rows.Clear();
                DtAllocate3.Rows.Clear();
                DtAllocate4.Rows.Clear();
                for (int i = 0; i < GrdSaleRetInsp.RowCount - 1; i++)
                {
                    DRow = Dt2.NewRow();
                    DRow["InspNo"] = Convert.ToString(com);
                    DRow["Charact"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[0].Value);
                    DRow["Parameter"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[1].Value);
                    DRow["TolMin"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[2].Value);
                    DRow["TOLMax"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[3].Value);
                    DRow["Method"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[4].Value);
                    DRow["M1"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[5].Value);
                    DRow["M2"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[6].Value);
                    DRow["M3"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[7].Value);
                    DRow["M4"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[8].Value);
                    DRow["M5"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[9].Value);
                    DRow["M6"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[10].Value);
                    DRow["M7"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[11].Value);
                    DRow["M8"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[12].Value);
                    DRow["M9"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[13].Value);
                    DRow["M10"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[14].Value);
                    DRow["Deviation"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[15].Value);
                    DRow["NCRNo"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[16].Value);
                    DRow["Remarks"] = Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[17].Value);
                    DRow["slno"] = Convert.ToInt32(i + 1);
                    Dt2.Rows.Add(DRow);
                    DtAllocate = Dt2;
                }

                for (int i = 0; i < GrdNewSLNo.RowCount - 1; i++)
                {
                    DRow1 = DtData2.NewRow();
                    DRow1["InspectionNo"] = Convert.ToString(com);
                    DRow1["MfgLocationCode"] = Convert.ToString(GrdNewSLNo.Rows[i].Cells[0].Value);
                    DRow1["BatchPreFix"] = Convert.ToString(GrdNewSLNo.Rows[i].Cells[1].Value);
                    DRow1["StartingNo"] = Convert.ToString(GrdNewSLNo.Rows[i].Cells[2].Value);
                    DRow1["EndingNo"] = Convert.ToString(GrdNewSLNo.Rows[i].Cells[3].Value);
                    DRow1["SlNo"] = Convert.ToInt32(i + 1);
                    DtData2.Rows.Add(DRow1);
                    DtAllocate2 = DtData2;
                }

                for (int i = 0; i < GrdGrnSerial.RowCount - 1; i++)
                {
                    DRow2 = DtData3.NewRow();
                    DRow2["InspectionNo"] = Convert.ToString(com);
                    DRow2["MfgLocationCode"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[0].Value);
                    DRow2["BatchNo"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[1].Value);
                    DRow2["BatchQty"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[2].Value);
                    DRow2["SerialNo"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[3].Value);
                    DRow2["BSlNo"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[4].Value);
                    DRow2["SlNo"] = Convert.ToInt32(i + 1);
                    DtData3.Rows.Add(DRow2);
                    DtAllocate3 = DtData3;
                }

                for (int i = 1; i < FlxMissing.Rows.Count; i++)
                {
                    DRow3 = DtData4.NewRow();
                    DRow3["InspectionNo"] = Convert.ToString(com);
                    DRow3["MainItemCode"] = TxtItemCode.Text;
                    DRow3["GridItemCode"] = Convert.ToString(FlxMissing[i, 1]);
                    DRow3["ShortageQty"] = Convert.ToDouble(FlxMissing[i, 3]);
                    DRow3["SlNo"] = Convert.ToInt32(i);
                    DtData4.Rows.Add(DRow3);
                    DtAllocate4 = DtData4;
                }

                DtAllocate1 = DtData1;
                DtAllocateSl = dtSl;
                DTCondAcptAllocate = DTCondAcptData;
                DTReworkAllocate = DTReworkData;
                DTScrapAllocate = DTScrapData;

                int ChkRetGrn=0;
                if (chkRetGrn.Checked == true)
                {
                    ChkRetGrn = 1;
                }
                else
                {
                    ChkRetGrn = 0;
                }

                // Inert Blayer function
                DtInsert = BL.GETSALESRETURNINSPHD(Flagtype, com.ToString(), TxtInspDate.Text, TxtAccYear.Text,
                _intIncNo.ToString(), TxtSuppCode.Text, TxtGrnNo.Text, TxtGrnDate.Text,
                TxtGroupCode.Text, TxtItemCode.Text, TxtUom.Text,
                TxtGRNQty.Text, TxtInspQty.Text, TxtRejQty.Text, TxtInspBy.Text, TxtAppBy.Text, TxtCertNo.Text,
                TxtCertDate.Text, TxtBillNo.Text, TxtBillDate.Text, TxtRemarks.Text,
                SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
                DtAllocate, DtAllocate1, DtAllocateSl, TxtLocationCode.Text, TxtAccQty.Text, TxtCondAcptQty.Text,
                TxtReturnParty.Text, TxtReworkQty.Text, TxtPendingGrn.Text, DTCondAcptAllocate, DTReworkAllocate, CmbType.Text, ChkRetGrn, DTScrapAllocate, TxtScrub.Text, DtAllocate2, DtAllocate3, DtAllocate4);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Inspection No" + " " + Convert.ToString(TxtInspNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SetFunctionalrights("Quality", "Sales Return Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    
                    TxtInspNo.ReadOnly = true;
                    Dt2.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    GrdSaleRetInsp.Rows.Clear();
                    GrdGrnSlMain.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    TxtAccQty.ReadOnly = false;
                    TxtCondAcptQty.ReadOnly = false;
                    digit();
                    chkRetGrn.Checked = false;
                    DtAllocateSl.Rows.Clear();
                    GrdNewSLNo.Rows.Clear();
                    GrdGrnSerial.Rows.Clear();
                    FlxMissing.Rows.Count = 1;
                    FlxMissing.Rows.Count = 2;
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtAllocate2.Rows.Clear();
                    DtAllocate3.Rows.Clear();
                    DtAllocate4.Rows.Clear();
                    CodeGen();
                    TxtInspBy.Text = MdlAuto.StrUserName;
                    DTP1.Value = DateTime.Now;
                    TxtLocationCode.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "BatchLocation":
                        SW.SWComSearch("select distinct MfgPreFix,MfgCode,MfgName from Tbl_MFGLocation", "BatchLocation", "MfgPreFix", "MfgCode", this, "", "MFG Location", "Vendor Code", "ASC", "MfgName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MissingItem":
                        SW.SWComSearch("select distinct b.GrdItemCode,c.ItemName,b.Norms from Tbl_BOMHd a,Tbl_BOMDt b,Tbl_ItemHd c where a.ItemCode=b.ItemCode and b.GrdItemCode=c.ItemCode and a.ItemCode='" + TxtItemCode.Text + "'", "MissingItem", "GrdItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.Norms", "Norms", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "REASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "REASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ReworkREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "ReworkREASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "OPCODE":
                        SW.SWComSearch(" select Distinct b.OperationCode,b.OperationName  from Tbl_FlowProcessDt a,Tbl_Operation as b where a.OpCode=b.OperationCode and  a.ItemCode='" + TxtItemCode.Text + "'", "OPCODE", "b.OperationCode", "b.OperationName", this, "where", "Operation  Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "VendorCode":
                        SW.SWComSearch("select PartyCode,PartyName from Tbl_vendorhd where partytype IN ('SubContractor' ,'Both') ", "VendorCode", "PartyCode", "PartyName", this, "where", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "OPCODERej":
                        SW.SWComSearch(" select Distinct b.OperationCode,b.OperationName  from Tbl_FlowProcessDt a,Tbl_Operation as b where a.OpCode=b.OperationCode and  a.ItemCode='" + TxtItemCode.Text + "'", "OPCODERej", "b.OperationCode", "b.OperationName", this, "where", "Operation  Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "VendorCodeRej":
                        SW.SWComSearch("select PartyCode,PartyName from Tbl_vendorhd where partytype IN ('SubContractor' ,'Both') ", "VendorCodeRej", "PartyCode", "PartyName", this, "where", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "CondAcptREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "CondAcptREASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ScrapREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "ScrapREASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SUPPLIER":
                        if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked==false)
                        {
                            SW.SWComSearch("select Distinct SupplierCode,SupplierName from ViwSalesReturnPnd where  LocationCode='" + TxtLocationCode.Text + "'  ", "SUPPLIER", "SupplierCode", "SupplierName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (MdlAuto.StrSelectedTab == 1)
                        {
                            SW.SWComSearch("select Distinct SupplierCode,SupplierName from ViwSalesReturnPnd where  LocationCode='" + TxtLocationCode.Text + "'", "SUPPLIER", "SupplierCode", "SupplierName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                       
                        break;

                    case "INSPBY":
                        SW.SWComSearch("select Distinct EmployeeCode,EmployeeName from TBL_EmployeeMaster", "INSPBY", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "APPBY":
                        SW.SWComSearch("select Distinct EmployeeCode,EmployeeName  from TBL_EmployeeMaster", "APPBY", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ITEM":
                        if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked == false)
                        {
                            SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwSalesReturnPnd a,Tbl_SalesReturnDt b  where  a.GrnNo=b.SalesReturnNo and a.itemcode=b.itemcode  and LEFT(a.ItemCode,2)<>'AD' and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "'", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        }
                        //else if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked == true)
                        //{
                        //    SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b where  a.GrnNo=b.GrnNo and a.itemcode=b.itemcode  and LEFT(a.ItemCode,2)<>'AD' and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "'", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        //}
                        else if (MdlAuto.StrSelectedTab == 1)
                        {
                            SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwSalesReturnPnd a,Tbl_SalesReturnDt b  where  a.GrnNo=b.SalesReturnNo and a.itemcode=b.itemcode  and LEFT(a.ItemCode,2)='AD' and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "'", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        }
                        break;

                    

                    case "Location":
                       // SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                       SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;

                    case "selectGroup":

                        //if (chkRetGrn.Checked == true)
                        //{
                        //    if (TxtsItemName.Text == "")
                        //    {
                        //        SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwRetGrnInspPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    }
                        //    else
                        //    {
                        //        SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwRetGrnInspPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode ='" + TxtSItemCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    }
                        //}
                        //else if (chkRetGrn.Checked == false)
                        {
                            if (TxtsItemName.Text == "")
                            {
                                SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwSalesReturnPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwSalesReturnPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode ='" + TxtSItemCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "selectItem":
                        //if (chkRetGrn.Checked == true)
                        //{

                        //    if (TxtGrpName.Text == "")
                        //    {
                        //        SW.SWComSearch("select distinct ItemCode,ItemName  from ViwRetGrnInspPnd where LocationCode='" + TxtLocationCode.Text + "'", "selectItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    }
                        //    else
                        //    {
                        //        SW.SWComSearch("select distinct a.ItemCode,a.ItemName  from ViwRetGrnInspPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and b.MainGroup ='" + TxtGrpCode.Text + "' and a.ItemCode=b.ItemCode", "selectItem", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    }
                        //}
                        //else if (chkRetGrn.Checked == false)
                        {

                            if (TxtGrpName.Text == "")
                            {
                                SW.SWComSearch("select distinct ItemCode,ItemName  from ViwSalesReturnPnd where LocationCode='" + TxtLocationCode.Text + "'", "selectItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwSalesReturnPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and b.MainGroup ='" + TxtGrpCode.Text + "' and a.ItemCode=b.ItemCode", "selectItem", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "INSPNO":
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");

                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and A.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }


                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }



                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "'  and  c.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "'  and  c.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }


                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and  c.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.SuppCode as PartyCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "'and  a.LocationCode='" + txtLocation1.Text + "'  and  c.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.CustomerName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }


                        break;



                    case "Item1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Cod", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }



                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text!= "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  c.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  c.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.PartyName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and  b.PartyName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;

                    case "Supplier1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.SuppCode,c.CustomerName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SuppCode", "c.CustomerName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;




                    case "Grn1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;
                    case "Location1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c, Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "d.LocationName", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c, Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from SalesReturnInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.SuppCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and  a.GRNNo='" + txtGrn1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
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
                    case "BatchLocation":
                        int RowCount = GrdNewSLNo.RowCount;
                        if ((GrdNewSLNo.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdNewSLNo.RowCount;
                            GrdNewSLNo.Rows.Add();
                            GrdNewSLNo.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdNewSLNo.Rows[RowCount - 1].Cells[1].Selected = true;
                            GrdNewSLNo.CurrentCell = GrdNewSLNo.Rows[RowCount - 1].Cells[1];
                        }
                        else
                        {
                            GrdNewSLNo.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdNewSLNo.CurrentRow.Cells[1].Selected = true;
                            GrdNewSLNo.CurrentCell = GrdNewSLNo.CurrentRow.Cells[1];
                        }
                        break;

                    case "MissingItem":
                        if (SWNEW.SWFlexGridCheckReapted(FlxMissing, FrmView.listvar, 1))
                        {
                            FlxMissing[FlxMissing.RowSel, 1] = FrmView.listvar;
                            FlxMissing[FlxMissing.RowSel, 2] = FrmView.ListSubVar;
                            FlxMissing[FlxMissing.RowSel, 4] = FrmView.ListSubVar1;
                            FlxMissing[FlxMissing.RowSel, 3] = "0.00";
                            FlxMissing.Select(FlxMissing.RowSel,3);
                            SWNEW.SWRowHeaderNocomp(FlxMissing);
                        }
                        else
                        {
                            MessageBox.Show("This Item Code Already Exist", SW.strCompanyName);
                        }
                          break;

                    case "REASON":
                        int RowCount6;
                        if (SW.SWGridCheckReaptedTwo(GrdRejReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdRejReason.Rows.Add();
                            RowCount6 = GrdRejReason.RowCount;
                            GrdRejReason.Rows[RowCount6 - 2].Cells[0].Value = FrmView.listvar;
                            GrdRejReason.Rows[RowCount6 - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdRejReason.Rows[RowCount6 - 2].Cells[2].Selected = true;
                            GrdRejReason.CurrentCell = GrdRejReason.Rows[RowCount6 - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "ScrapREASON":
                        int SRowCount;
                        if (SW.SWGridCheckReaptedTwo(GrdScrapreason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdScrapreason.Rows.Add();
                            SRowCount = GrdScrapreason.RowCount;
                            GrdScrapreason.Rows[SRowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdScrapreason.Rows[SRowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdScrapreason.Rows[SRowCount - 2].Cells[2].Selected = true;
                            GrdScrapreason.CurrentCell = GrdScrapreason.Rows[SRowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "ReworkREASON":
                        
                         
                        if (SW.SWGridCheckReaptedTwo(GrdReworkReason, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                        {
                         
                            GrdReworkReason.CurrentRow.Cells[2].Value = FrmView.listvar;
                            GrdReworkReason.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                            GrdReworkReason.CurrentRow.Cells[4].Selected = true;
                            GrdReworkReason.CurrentCell = GrdReworkReason.CurrentRow.Cells[4];
                        }
                            else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }

                        break;
                    case "VendorCode":

                        if (SW.SWGridCheckReapted(GrdReworkReason, FrmView.listvar, 6))
                        {

                            RowCount = GrdReworkReason.RowCount;
                            GrdReworkReason.Rows[RowCount - 2].Cells[6].Value = FrmView.listvar;

                        }
                        else
                        {
                            MessageBox.Show("This Vendor Code Already Exist", SW.strCompanyName);
                        }
                        break;
                         
                    case  "OPCODE":
                             int RowCount1;
                        if (SW.SWGridCheckReaptedTwo(GrdReworkReason, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                        {
                            GrdReworkReason.Rows.Add();
                            RowCount1 = GrdReworkReason.RowCount;
                            GrdReworkReason.Rows[RowCount1 - 2].Cells[0].Value = FrmView.listvar;
                            GrdReworkReason.Rows[RowCount1 - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdReworkReason.Rows[RowCount1 - 2].Cells[2].Selected = true;
                            GrdReworkReason.CurrentCell = GrdReworkReason.Rows[RowCount1 - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Operation Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "VendorCodeRej":

                        if (SW.SWGridCheckReapted(GrdRejReason, FrmView.listvar, 6))
                        {

                            RowCount = GrdRejReason.RowCount;
                            GrdRejReason.Rows[RowCount - 2].Cells[6].Value = FrmView.listvar;

                        }
                        else
                        {
                            MessageBox.Show("This Vendor Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "OPCODERej":
                        int RowCountHS;
                        if (SW.SWGridCheckReaptedTwo(GrdRejReason, FrmView.listvar, FrmView.ListSubVar, 3, 4))
                        {
                           // GrdRejReason.Rows.Add();
                            RowCountHS = GrdRejReason.RowCount;
                            GrdRejReason.Rows[RowCountHS - 2].Cells[3].Value = FrmView.listvar;
                            GrdRejReason.Rows[RowCountHS - 2].Cells[4].Value = FrmView.ListSubVar;
                     
                        }
                        else
                        {
                            MessageBox.Show("This Operation Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "CondAcptREASON":
                        int RowCount2;
                        if (SW.SWGridCheckReaptedTwo(GrdCondReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdCondReason.Rows.Add();
                            RowCount2 = GrdCondReason.RowCount;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[0].Value = FrmView.listvar;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[2].Selected = true;
                            GrdCondReason.CurrentCell = GrdCondReason.Rows[RowCount2 - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;


                    case "INSPBY":
                        TxtInspBy.Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        chkRetGrn.Checked = false;
                        TxtSuppCode.Focus();
                        break;

                    case "APPBY":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        TxtCertNo.Focus();
                        break;

                    case "INSPNO":
                        TxtInsp1.Text = Convert.ToString(FrmView.listvar);
                        break;
                    case "Supplier1":
                        txtSupplier1.Text = FrmView.ListSubVar;
                        break;
                    case "Grn1":
                        txtGrn1.Text = FrmView.listvar;
                        break;
                    case "Location1":
                        txtLocation1.Text = FrmView.listvar;
                        break;
                    case "Item1":
                        txtItem1.Text = FrmView.ListSubVar;
                        break;

                    case "SUPPLIER":
                        TxtSuppCode.Text = FrmView.listvar;
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtGrnNo.Focus();
                        TxtGrnNo.Text = "";
                        TxtGrnDate.Text = "";
                        TxtGroupCode.Text = "";
                        TxtGroupName.Text = "";
                        TxtItemCode.Text = "";
                        TxtItemName.Text = "";
                        TxtGRNQty.Text = "0";
                        TxtPendingGrn.Text = "0";
                        TxtUom.Text = "";
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                        GrdSaleRetInsp.Rows.Clear();
                        digit();
                        break;

                    case "ITEM":
                        TxtGrnNo.Text = FrmView.listvar;
                        TxtGrnDate.Text = (Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy"));
                        TxtGroupCode.Text = FrmView.ListSubVar1;
                        TxtItemCode.Text = FrmView.ListSubVar2;
                        TxtItemName.Text = FrmView.ListSubVar3;
                        TxtGRNQty.Text = FrmView.ListSubVar4;
                        TxtPendingGrn.Text = FrmView.ListSubVar5;
                        TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar2, "", "", "", "");
                        TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", FrmView.ListSubVar1);
                        TxtBillNo.Text = SW.SWGet_Name("DCNo", "Tbl_SupGrnHd", "GrnNo", FrmView.listvar);
                        if (Convert.ToString(SW.SWGet_Name("DCDate", "Tbl_SupGrnHd", "GrnNo", FrmView.listvar)) == "")
                        {
                            TxtBillDate.Text = "";
                        }
                        else
                        {
                            TxtBillDate.Text = Convert.ToDateTime(SW.SWGet_Name("DCDate", "Tbl_SupGrnHd", "GrnNo", FrmView.listvar)).ToString("dd/MM/yyyy");
                        }
                        GrdSaleRetInsp.Rows.Clear();
                        DisplayMaterial(FrmView.ListSubVar1, FrmView.ListSubVar2);

                        digit();

                        break;


                    case "selectGroup":
                        TxtGrpCode.Text = FrmView.listvar;
                        TxtGrpName.Text = FrmView.ListSubVar;
                        
                        break;



                    case "selectItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtsItemName.Text = FrmView.ListSubVar;
                        
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayMaterial(String MaterialCode, String MaterialName)
        {
            try
            {
                DataTable dtmatdisp = new DataTable();
                dtmatdisp = BL.GETSALESRETURNINSP("DisplayMaterial", MaterialName, "", "", "", "", "", "", "", "", "", "", "");
                GrdSaleRetInsp.Rows.Clear();

                if (dtmatdisp.Rows.Count > 0)
                {
                    for (int i = 0; i < dtmatdisp.Rows.Count; i++)
                    {
                        GrdSaleRetInsp.Rows.Add();
                        GrdSaleRetInsp.Rows[i].Cells[0].Value = dtmatdisp.Rows[i]["Characterstics"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[1].Value = dtmatdisp.Rows[i]["Specification"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[2].Value = dtmatdisp.Rows[i]["Tolerancemin"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[3].Value = dtmatdisp.Rows[i]["ToleranceMax"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[4].Value = dtmatdisp.Rows[i]["MethodCheck"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[0].ReadOnly = true;
                        GrdSaleRetInsp.Rows[i].Cells[1].ReadOnly = true;
                        GrdSaleRetInsp.Rows[i].Cells[2].ReadOnly = true;
                        GrdSaleRetInsp.Rows[i].Cells[3].ReadOnly = true;
                        GrdSaleRetInsp.Rows[i].Cells[4].ReadOnly = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String Type, String INSPNO)
        {
            try
            {
                DataTable ds = new DataTable();
                ds = BL.GETSALESRETURNINSP(Type, INSPNO, "", "", "", "", "", "", "", "", "", "", "");
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    
                    
                    TxtSuppCode.Text = ds.Rows[0]["SuppCode"].ToString();
                    TxtSuppName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtSuppCode.Text);
                    TxtGrnNo.Text = ds.Rows[0]["GRNNO"].ToString();
                    if (Convert.ToString(ds.Rows[0]["GRNDT"]) == "")
                    {
                        TxtGrnDate.Text = "";
                    }
                    else
                    {
                        TxtGrnDate.Text = Convert.ToDateTime(ds.Rows[0]["GRNDT"]).ToString("dd/MM/yyyy");
                    }
                    TxtBillNo.Text = ds.Rows[0]["BillNo"].ToString();
                    if (Convert.ToString(ds.Rows[0]["BillDt"]) == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = Convert.ToDateTime(ds.Rows[0]["BillDt"]).ToString("dd/MM/yyyy");
                    }
                    TxtGroupCode.Text = ds.Rows[0]["GroupCode"].ToString();
                    TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtGroupCode.Text);
                    TxtItemCode.Text = ds.Rows[0]["ItemCode"].ToString();
                    TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                    TxtGRNQty.Text = ds.Rows[0]["GRNQty"].ToString();
                    TxtUom.Text = ds.Rows[0]["UOM"].ToString();
                    TxtInspQty.Text = ds.Rows[0]["InspectionQty"].ToString();
                    TxtRejQty.Text = ds.Rows[0]["RejQty"].ToString();
                    TxtRemarks.Text = ds.Rows[0]["Remarks"].ToString();
                    TxtAppBy.Text = ds.Rows[0]["AppBy"].ToString();
                    TxtInspBy.Text = ds.Rows[0]["InspBy"].ToString();
                    TxtCertNo.Text = ds.Rows[0]["CertNo"].ToString();
                    if (Convert.ToString(ds.Rows[0]["CertDate"]) == "")
                    {
                        TxtCertDate.Text = "";
                    }
                    else
                    {
                        TxtCertDate.Text = Convert.ToDateTime(ds.Rows[0]["CertDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtLocationCode.Text = ds.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtAccQty.Text = ds.Rows[0]["AcceptedQty"].ToString();
                    TxtCondAcptQty.Text = ds.Rows[0]["ConditionAcptQty"].ToString();
                    TxtPendingGrn.Text = ds.Rows[0]["GRNPending"].ToString();
                    TxtScrub.Text = ds.Rows[0]["ScrapQty"].ToString();
                    TxtReworkQty.Text = ds.Rows[0]["ReworkQty"].ToString();
                    TxtReturnParty.Text = ds.Rows[0]["ReturnPartyQty"].ToString();
                    CmbType.Text = ds.Rows[0]["InspType"].ToString();

                    if (ds.Rows[0]["ChkRetGRn"].ToString() == "1")
                    {
                        chkRetGrn.Checked = true;
                    }
                    else
                    {
                        chkRetGrn.Checked = false;
                    }
                    chkRetGrn.Enabled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Type, String INSPNO)
        {
            try
            {
                DataTable ds = new DataTable();
                ds = BL.GETSALESRETURNINSP(Type, INSPNO, "", "", "", "", "", "", "", "", "", "", "");
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    GrdSaleRetInsp.Rows.Clear();
                    for (int i = 0; i < ds.Rows.Count; i++)
                    {
                        GrdSaleRetInsp.Rows.Add();
                        GrdSaleRetInsp.Rows[i].Cells[0].Value = ds.Rows[i]["Charact"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[1].Value = ds.Rows[i]["Parameter"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[2].Value = ds.Rows[i]["TOLMIN"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[3].Value = ds.Rows[i]["TOLMAX"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[4].Value = ds.Rows[i]["METHOD"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[5].Value = ds.Rows[i]["M1"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[6].Value = ds.Rows[i]["M2"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[7].Value = ds.Rows[i]["M3"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[8].Value = ds.Rows[i]["M4"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[9].Value = ds.Rows[i]["M5"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[15].Value = ds.Rows[i]["Deviation"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[16].Value = ds.Rows[i]["NCRNO"].ToString();
                        GrdSaleRetInsp.Rows[i].Cells[17].Value = ds.Rows[i]["Remarks"].ToString();
                        //if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", ds.Rows[i]["Character"].ToString(),
                        //    "Specification", ds.Rows[i]["Specification"].ToString(), "ItemCode", TxtItemCode.Text) == false)
                        if (SW.ChkRepeatDataTwo("Tbl_ItemSpecification", "Characterstics", ds.Rows[i]["Charact"].ToString(), "ItemCode", TxtItemCode.Text) == false)
                        {
                            GrdSaleRetInsp.Rows[i].Cells[0].ReadOnly = true;
                            GrdSaleRetInsp.Rows[i].Cells[1].ReadOnly = true;
                            GrdSaleRetInsp.Rows[i].Cells[2].ReadOnly = true;
                            GrdSaleRetInsp.Rows[i].Cells[3].ReadOnly = true;
                            GrdSaleRetInsp.Rows[i].Cells[4].ReadOnly = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInner(String Type, String InspNo)
        {
            try
            {
                DtData1 = BL.GETSALESRETURNINSP(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayCondAcptInner(String Type, String InspNo)
        {
            try
            {
                DTCondAcptData = BL.GETSALESRETURNINSP(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayReworkInner(String Type, String InspNo)
        {
            try
            {
                DTReworkData = BL.GETSALESRETURNINSP(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayScrapInner(String Type, String InspNo)
        {
            try
            {
                DTScrapData = BL.GETSALESRETURNINSP(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayMainSLInner(String Type, String InspNo)
        {
            DataTable ds = new DataTable();
            ds = BL.GETSALESRETURNINSP(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            int row = ds.Rows.Count;
            if (row > 0)
            {
                GrdNewSLNo.Rows.Clear();
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    GrdNewSLNo.Rows.Add();
                    GrdNewSLNo.Rows[i].Cells[0].Value = ds.Rows[i]["MfgLocationCode"].ToString();
                    GrdNewSLNo.Rows[i].Cells[1].Value = ds.Rows[i]["BatchPreFix"].ToString();
                    GrdNewSLNo.Rows[i].Cells[2].Value = ds.Rows[i]["StartingNo"].ToString();
                    GrdNewSLNo.Rows[i].Cells[3].Value = ds.Rows[i]["EndingNo"].ToString();
                }
                TotalSerialNo();
            }
        }

        public void DisplaySubSLInner(String Type, String InspNo)
        {
            DataTable ds = new DataTable();
            ds = BL.GETSALESRETURNINSP(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            int row = ds.Rows.Count;
            if (row > 0)
            {
                GrdGrnSerial.Rows.Clear();
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    GrdGrnSerial.Rows.Add();
                    GrdGrnSerial.Rows[i].Cells[0].Value = ds.Rows[i]["MfgLocationCode"].ToString();
                    GrdGrnSerial.Rows[i].Cells[1].Value = ds.Rows[i]["BatchNo"].ToString();
                    GrdGrnSerial.Rows[i].Cells[2].Value = ds.Rows[i]["BatchQty"].ToString();
                    GrdGrnSerial.Rows[i].Cells[3].Value = ds.Rows[i]["SerialNo"].ToString();
                    GrdGrnSerial.Rows[i].Cells[4].Value = ds.Rows[i]["BSlNo"].ToString();
                }
            }
        }

        public void DisplayMissingSLInner(String Type, String InspNo)
        {
            DataTable ds = new DataTable();
            ds = BL.GETSALESRETURNINSP(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            int row = ds.Rows.Count;
            if (row > 0)
            {
                FlxMissing.Rows.Count = 1;
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    FlxMissing.Rows.Add();
                    FlxMissing[i + 1, 1] = ds.Rows[i]["GridItemCode"].ToString();
                    FlxMissing[i + 1, 2] = ds.Rows[i]["ItemName"].ToString();
                    FlxMissing[i + 1, 3] = ds.Rows[i]["ShortageQty"].ToString();
                    FlxMissing[i + 1, 4] = ds.Rows[i]["Norms"].ToString();
                }
            }
        }

        public void DisplayInnerSl(String Type, String InspNo)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    dtSl.Rows.Clear();
                    dtSl = BL.GETSALESRETURNINSP("SelectInnerSl", Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "", "", "", "");
                    // dtSl = BL.GETSALESRETURNINSP(Type, InspNo);
                    //GrdGrnSlMain.Rows.Clear();
                    //if (dtSl.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < dtSl.Rows.Count; i++)
                    //    {
                    //        GrdGrnSlMain.Rows.Add();
                    //        GrdGrnSlMain.Rows[i].Cells[0].Value = dtSl.Rows[i]["MfgLocationCode"].ToString();
                    //        GrdGrnSlMain.Rows[i].Cells[1].Value = dtSl.Rows[i]["BatchNo"].ToString();
                    //        GrdGrnSlMain.Rows[i].Cells[2].Value = dtSl.Rows[i]["SerialNo"].ToString();
                    //        GrdGrnSlMain.Rows[i].Cells[3].Value = dtSl.Rows[i]["BSlNo"].ToString();
                    //        if (Convert.ToInt32(dtSl.Rows[i]["Accepted"]) == 1)
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[4].Value = true;

                    //        }
                    //        else
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[4].Value = false;

                    //        }
                    //        if (Convert.ToInt32(dtSl.Rows[i]["Rejected"]) == 1)
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[5].Value = true;

                    //        }
                    //        else
                    //        {
                    //            GrdGrnSlMain.Rows[i].Cells[5].Value = false;

                    //        }
                    //        //GrdGrnSlMain.Rows[i].Cells[4].Value = dtSl.Rows[i]["Accepted"].ToString();
                    //        //GrdGrnSlMain.Rows[i].Cells[5].Value = dtSl.Rows[i]["Rejected"].ToString();
                    //        TxtSlAccpQty.Text = dtSl.Rows[0]["TotalAcceptedQty"].ToString();
                    //        TxtSlRejQty.Text = dtSl.Rows[0]["TotalRejQty"].ToString();
                    //    }
                    //}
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void TxtInspDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (StrAction == "Submit" || StrAction == "UPDATE" || StrAction == "Edit" || StrAction == "DELETE")
                //{
                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtInspDate);
                //        }

                //        else
                //        {
                //            e.Handled = true;
                //        }
                //    }
                //    else
                //    {
                //        e.Handled = false;
                //    }
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtInspDate.Text != "")
                {
                    if (TxtInspDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtInspDate.Text);
                        TxtInspDate.Clear();
                        TxtInspDate.Focus();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SUPPLIER");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSuppCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(LblS3, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SUPPLIER");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SUPPLIER");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSuppCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ITEM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS5, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ITEM");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("ITEM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtGrnDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtGrnDate);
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

        private void TxtGrnDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtGrnDate.Text != "")
                {
                    if (TxtGrnDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtGrnDate.Text);
                        TxtGrnDate.Clear();
                        TxtGrnDate.Focus();
                    }
                    else if (TxtGrnDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("GRN Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtGrnDate.Text), "Inspection Date") == false)
                        {
                            TxtGrnDate.Text = "";
                            TxtGrnDate.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRecdQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = false;
        }

        private void TxtInspQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtInspQty.Text), e);
        }

        private void TxtInspQty_Leave(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtInspQty.Text.ToString() == "")
                {
                    TxtInspQty.Text = "0";
                }

                if (Convert.ToDouble(TxtInspQty.Text) > 0)
                {

                    double OldQty = Convert.ToDouble(SW.SWGetTblFld("InspectionQty", "SalesReturnInspHd", "InspNo", TxtLocationCode.Text + TxtInspNo.Text+"/"+TxtAccYear.Text, "", "", "", ""));
                    string PendingGRN="";
                    //if (chkRetGrn.Checked == true)
                    //{
                    //    PendingGRN = SW.SWGet_NameTwo("QTY", "ViwRetGrnInspPnd", "GrnNo", TxtGrnNo.Text, "ItemCode", TxtItemCode.Text); 
                    //}
                    //else if (chkRetGrn.Checked == false)
                    {
                        PendingGRN = SW.SWGet_NameTwo("QTY", "ViwSalesReturnPnd", "GrnNo", TxtGrnNo.Text, "ItemCode", TxtItemCode.Text);
                    }


                    if (string.IsNullOrEmpty(PendingGRN))
                    { 
                        PendingGRN="0.0";
                    }
                    
                    if ((Convert.ToDouble(PendingGRN)+Convert.ToDouble(OldQty)) < Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Inspection Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtPendingGrn.Text = Math.Round(Convert.ToDecimal(PendingGRN),2).ToString();
                        TxtInspQty.Focus();
                        return;
                    }
                    //else
                    //{
                        //Double PndIssue;
                        //PndIssue = Convert.ToDouble(PendingGRN) - Convert.ToDouble(TxtInspQty.Text);
                        //TxtPendingGrn.Text = Math.Round(Convert.ToDecimal(PndIssue), 2).ToString();

                        //DataTable dta = new DataTable();
                        //string slapllicable = "";
                        //dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
                        //if (dta.Rows.Count > 0)
                        //{
                        //    slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
                        //}
                        //if (slapllicable == "Yes")
                        //{
                        //    groupBox1.Visible = false;
                        //    groupBox2.Visible = false;
                        //    groupBox3.Visible = false;
                        //    GrbReason.Visible = false;
                        //    PnlPendingGRN.SendToBack();
                        //    PnlAcceptQty.SendToBack();
                        //    GrbReason.SendToBack();
                        //    PnlReworkQty.SendToBack();
                        //    PnlCondAcptQty.SendToBack();

                        //    PnlGrnserial.Visible = true;
                        //    TxtAccQty.ReadOnly = true;
                        //    TxtCondAcptQty.ReadOnly = true;

                        //    TxtSlItemCode.Text = TxtItemCode.Text;
                        //    TxtSlItemName.Text = TxtItemName.Text;
                        //    TxtSlQty.Text = TxtInspQty.Text;
                        //    if (BtnSubmit.Text == "&Submit")
                        //    {
                        //        DataTable dt = new DataTable();
                        //        dt = BL.SelectSalesReturnInsp("Insp", TxtGrnNo.Text, TxtItemCode.Text);
                        //        GrdGrnSlMain.Rows.Clear();
                        //        if (dt.Rows.Count > 0)
                        //        {
                        //            for (int i = 0; i < dt.Rows.Count; i++)
                        //            {
                        //                GrdGrnSlMain.Rows.Add();
                        //                GrdGrnSlMain.Rows[i].Cells[0].Value = dt.Rows[i]["MfgLocationCode"].ToString();
                        //                GrdGrnSlMain.Rows[i].Cells[1].Value = dt.Rows[i]["BatchNo"].ToString();
                        //                GrdGrnSlMain.Rows[i].Cells[2].Value = dt.Rows[i]["SerialNo"].ToString();
                        //                GrdGrnSlMain.Rows[i].Cells[3].Value = dt.Rows[i]["BSlNo"].ToString();
                        //            }
                        //        }
                        //    }
                        //    if (dtSl.Rows.Count >= 1)
                        //    {
                        //        FillInnerGridSl(dtSl, "dtSl");
                        //    }
                        
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRejReason_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtReturnParty.Text != "")
                {
                    if (float.Parse(TxtReturnParty.Text.Trim()) > 0)
                    {
                        //groupBox1.Visible = false;
                        //groupBox2.Visible = false;
                        //groupBox3.Visible = false;
                        GrbReason.Visible = true;
                        GrbReason.BringToFront();
                        //GrdSaleRetInsp.Visible = false;
                        //SW.SWTxtBoxVisibleFalse(this);
                        //SW.SWLabelVisibleFalse(this);
                        //BtnRejReason.Visible = false;
                        //BtnOk.Visible = true;
                        //LblDelRow.Visible = false;
                        //button1.Visible = true;
                        //GrdRejReason.Visible = true;
                        //GrdSaleRetInsp.Visible = false;
                        //DTP1.Visible = false;
                        //DTP2.Visible = false;
                        //DTP3.Visible = false;
                        //DTP4.Visible = false;
                        TxtInnRejQty.Text = TxtReturnParty.Text;
                        TxtInnGrnNo.Text = TxtGrnNo.Text;
                        txtInnGrnDt.Text = TxtGrnDate.Text;
                        TxtInnInsNo.Text = TxtInspNo.Text;
                        TxtInnInsDt.Text = TxtInspDate.Text;
                        GrdRejReason.Rows[0].Cells[0].Selected = true;
                        GrdRejReason.CurrentCell = GrdRejReason.Rows[0].Cells[0];
                    }
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    SW.SWNumeric(TxtRejQty.Text, e);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtRejQty.Text == "")
                {
                    TxtRejQty.Text = "0";
                }
                //else
                //{
                //    if (TxtIssueQty.Text != "")
                //    {
                //        Double dLot;
                //        dLot = Convert.ToDouble(TxtIssueQty.Text) - Convert.ToDouble(TxtRejQty.Text);
                //        //TxtAccptQty.Text = dLot.ToString();
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtBillDate);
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

        private void TxtBillDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtBillDate.Text != "")
                {
                    if (TxtBillDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtBillDate.Text);
                        TxtBillDate.Clear();
                        TxtBillDate.Focus();
                    }
                    else if (TxtBillDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Inspection Date") == false)
                        {
                            TxtBillDate.Text = "";
                            TxtBillDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("INSPBY");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
            //    FrmV.Show(this);
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(LblS10, LblHelp1, 0);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("INSPBY");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
            //        FrmV.Show(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    Callsearch("INSPBY");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label8, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("APPBY");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtCertDate_Enter(object sender, EventArgs e)
        {
            try
            {
                // SW.VisibleF1Hlp(DTP4, LblDate, 0);
                //LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCertDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtCertDate);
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

        private void TxtCertDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtCertDate.Text != "")
                {
                    if (TxtCertDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtCertDate.Text);
                        TxtCertDate.Clear();
                        TxtCertDate.Focus();
                    }
                    else if (TxtCertDate.Text != "")
                    {
                        if (SW.EntryDtChk("Test Certification Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtCertDate.Text), "Inspection Date") == false)
                        {
                            TxtCertDate.Text = "";
                            TxtCertDate.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtInspDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtGrnDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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
                TxtBillDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCertDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRejReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                {
                    LblHelpIn.Visible = true;
                }
                if (GrdRejReason.RowCount > 1)
                {
                    LblDelRow1.Visible = true;
                }
                else
                {
                    LblDelRow1.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRejReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                {
                    LblHelpIn.Visible = false;
                }
                if (GrdRejReason.RowCount > 1)
                {
                    LblInsRow1.Visible = true;
                }
                else
                {
                    LblInsRow1.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRejReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("REASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }


                else if (GrdRejReason.CurrentCell.ColumnIndex == 3)
                {
                    Callsearch("OPCODERej");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }

                else if (GrdRejReason.CurrentCell.ColumnIndex == 6)
                {
                    Callsearch("VendorCodeRej");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRejReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRejReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRejReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("REASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdRejReason.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("OPCODERej");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }

                    else if (GrdRejReason.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("VendorCodeRej");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdRejReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdRejReason);
                    InnerDataDelF2(DtData1, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRejReason.Rows.Insert(GrdRejReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRejReason);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSaleRetInsp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSaleRetInsp, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdSaleRetInsp);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSaleRetInsp.Rows.Insert(GrdSaleRetInsp.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdSaleRetInsp);
                SW.CopyAndPaste(GrdSaleRetInsp, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (TxtReturnParty.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdRejReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["INSPNO"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdRejReason.Rows.Add();
                                GrdRejReason.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["REASONCODE"].ToString();
                                GrdRejReason.Rows[intr].Cells[1].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "REASONCODE", Convert.ToString(GrdRejReason.Rows[intr].Cells[0].Value));
                                GrdRejReason.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["QTY"].ToString();
                                GrdRejReason.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["OPCode"].ToString();
                                GrdRejReason.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["OPName"].ToString();
                                GrdRejReason.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TobeProduceTo"].ToString();
                                GrdRejReason.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["VendorCode"].ToString();

                                intr += 1;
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

        private void FillInnerScrapGrid(DataTable DataTab, string st)
        {
            try
            {
                if (TxtScrub.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DTScrapData")
                    {
                        GrdScrapreason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DTScrapData.Rows[inti]["ScrapINSPNO"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdScrapreason.Rows.Add();
                                GrdScrapreason.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ScrapREASONCODE"].ToString();
                                GrdScrapreason.Rows[intr].Cells[1].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "REASONCODE", Convert.ToString(GrdScrapreason.Rows[intr].Cells[0].Value));
                                GrdScrapreason.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ScrapQTY"].ToString();
                                intr += 1;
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

        private void FillCondAcptInnerGrid(DataTable DataCondAcptTab, string st3)
        {
            try
            {
                if (TxtCondQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataCondAcptTab.ToString();
                    if (st3 == "DTCondAcptData")
                    {
                        GrdCondReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataCondAcptTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DTCondAcptData.Rows[inti]["CondAcptINSPNO"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdCondReason.Rows.Add();
                                GrdCondReason.Rows[intr].Cells[0].Value = DataCondAcptTab.Rows[inti]["CondAcptREASONCODE"].ToString();
                                GrdCondReason.Rows[intr].Cells[1].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "ReasonCode", Convert.ToString(GrdCondReason.Rows[intr].Cells[0].Value));
                                GrdCondReason.Rows[intr].Cells[2].Value = DataCondAcptTab.Rows[inti]["CondAcptQTY"].ToString();
                                intr += 1;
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

        private void FillReworkInnerGrid(DataTable DataReworkTab, string st4)
        {
            try
            {
                if (TxtReworkQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataReworkTab.ToString();
                    if (st4 == "DtReworkData")
                    {
                        GrdReworkReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataReworkTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DTReworkData.Rows[inti]["ReworkINSPNO"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdReworkReason.Rows.Add();
                                
                                GrdReworkReason.Rows[intr].Cells[0].Value = DataReworkTab.Rows[inti]["OPCode"].ToString();
                                GrdReworkReason.Rows[intr].Cells[1].Value = DataReworkTab.Rows[inti]["OPName"].ToString();

                                GrdReworkReason.Rows[intr].Cells[2].Value = DataReworkTab.Rows[inti]["ReworkREASONCODE"].ToString();
                                GrdReworkReason.Rows[intr].Cells[3].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "ReasonCode", Convert.ToString(GrdReworkReason.Rows[intr].Cells[0].Value));
                                GrdReworkReason.Rows[intr].Cells[4].Value = DataReworkTab.Rows[inti]["ReworkQTY"].ToString();
                                GrdReworkReason.Rows[intr].Cells[5].Value = DataReworkTab.Rows[inti]["TobeProduceTo"].ToString();
                                GrdReworkReason.Rows[intr].Cells[6].Value = DataReworkTab.Rows[inti]["VendorCode"].ToString();
                                intr += 1;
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

        private void FillInnerGridSl(DataTable DataTab, string st)
        {
            try
            {
                //if (TxtRejQty.Text != string.Empty)
                //{
                string str = null;
                str = DataTab.ToString();
                if (st == "dtSl")
                {

                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    GrdGrnSlMain.Rows.Clear();
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((dtSl.Rows[inti]["INSPNO"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                        {
                            GrdGrnSlMain.Rows.Add();
                            GrdGrnSlMain.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                            GrdGrnSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                            GrdGrnSlMain.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["SerialNo"].ToString();
                            GrdGrnSlMain.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["BSlNo"].ToString();

                            if (Convert.ToInt32(DataTab.Rows[inti]["Accepted"]) == 1)
                            {
                                GrdGrnSlMain.Rows[intr].Cells[4].Value = true;
                            }
                            else
                            {
                                GrdGrnSlMain.Rows[intr].Cells[4].Value = false;

                            }

                            if (Convert.ToInt32(DataTab.Rows[inti]["ConditionalAccepted"]) == 1)
                            {
                                GrdGrnSlMain.Rows[intr].Cells[5].Value = true;
                            }
                            else
                            {
                                GrdGrnSlMain.Rows[intr].Cells[5].Value = false;
                            }


                            if (Convert.ToInt32(DataTab.Rows[inti]["Rework"]) == 1)
                            {
                                GrdGrnSlMain.Rows[intr].Cells[6].Value = true;
                            }
                            else
                            {
                                GrdGrnSlMain.Rows[intr].Cells[6].Value = false;

                            }


                            if (Convert.ToInt32(DataTab.Rows[inti]["Rejected"]) == 1)
                            {
                                GrdGrnSlMain.Rows[intr].Cells[7].Value = true;
                            }
                            else
                            {
                                GrdGrnSlMain.Rows[intr].Cells[7].Value = false;

                            }


                            TxtSlAccpQty.Text = DataTab.Rows[inti]["TotalAcceptedQty"].ToString();
                            TxtSlRejQty.Text = DataTab.Rows[inti]["TotalRejQty"].ToString();
                            TxtSlCondAcpt.Text = DataTab.Rows[inti]["TotalCondiAcptQty"].ToString();
                            TxtSlRework.Text = DataTab.Rows[inti]["TotalReworkQty"].ToString();
                            intr += 1;
                        }
                    }
                }
                // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelSl(DataTable DT1)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((dtSl.Rows[j - 1]["InspNo"].ToString() == INSPNO))
                        {
                            dtSl.Rows.Remove(dtSl.Rows[j - 1]);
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == INSPNO))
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

        private void InnerDataDelF2(DataTable DT1, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntInspNo) && (DtData1.Rows[j - 1][1].ToString() == ReasonCode))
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

        private void InnerReworkDataDel(DataTable DT2)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTReworkData.Rows[j - 1][0].ToString() == INSPNO))
                        {
                            DTReworkData.Rows.Remove(DTReworkData.Rows[j - 1]);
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

        private void InnerReworkDataDelF2(DataTable DT2, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTReworkData.Rows[j - 1][0].ToString() == VntInspNo) && (DTReworkData.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DTReworkData.Rows.Remove(DTReworkData.Rows[j - 1]);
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

        private void InnerAcptDataDel(DataTable DT3)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT3.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTAcptData.Rows[j - 1][0].ToString() == INSPNO))
                        {
                            DTAcptData.Rows.Remove(DTAcptData.Rows[j - 1]);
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

        private void InnerScrapDataDel(DataTable DT3)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT3.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTScrapData.Rows[j - 1][0].ToString() == INSPNO))
                        {
                            DTScrapData.Rows.Remove(DTScrapData.Rows[j - 1]);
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

        private void InnerAcptDataDelF2(DataTable DT3, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT3.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTAcptData.Rows[j - 1][0].ToString() == VntInspNo) && (DTAcptData.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DTAcptData.Rows.Remove(DTAcptData.Rows[j - 1]);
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

        private void InnerScrapDataDelF2(DataTable DT4, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT4.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTScrapData.Rows[j - 1][0].ToString() == VntInspNo) && (DTScrapData.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DTScrapData.Rows.Remove(DTScrapData.Rows[j - 1]);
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

        private void InnerCondAcptDataDel(DataTable DT4)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT4.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTCondAcptData.Rows[j - 1][0].ToString() == INSPNO))
                        {
                            DTCondAcptData.Rows.Remove(DTCondAcptData.Rows[j - 1]);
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

        private void InnerCondAcptDataDelF2(DataTable DT4, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT4.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTCondAcptData.Rows[j - 1][0].ToString() == VntInspNo) && (DTCondAcptData.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DTCondAcptData.Rows.Remove(DTCondAcptData.Rows[j - 1]);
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

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            Double RejQty = 0, RejDtQty = 0;
            bool StrFlag = true;
            try
            {
                RejQty = Convert.ToDouble(TxtRejQty.Text);
                StrFlag = true;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                RejDtQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if (DataTab == DtData1)
                    {
                        if (DtData1.Rows[inti]["INSPNO"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim())
                        {
                            RejDtQty = RejDtQty + Convert.ToDouble(DataTab.Rows[inti]["QTY"].ToString());
                            intr += 1;
                        }
                    }
                }
                if (RejQty != RejDtQty)
                {
                    MessageBox.Show("Rejected Quantity and Reason Quantity Mismatch", SW.strCompanyName);
                    StrFlag = false;
                    goto End;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void TxtInnInsNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnInsNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnInsDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnInsDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtInnGrnDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void txtInnGrnDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.SuppressKeyPress = true;
        }

        private void TxtInnRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtUom_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRecdQty_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.Enter;
            if ((int)e.KeyCode == keyCode)
            {


                DataTable dta = new DataTable();
                string slapllicable = "";
                dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
                if (dta.Rows.Count > 0)
                {
                    slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
                }
                if (slapllicable == "Yes")
                {
                    groupBox1.Visible = false;
                    groupBox2.Visible = false;
                    groupBox3.Visible = false;
                    GrbReason.Visible = false;
                    PnlGrnserial.Visible = true;

                    TxtSlItemCode.Text = TxtItemCode.Text;
                    TxtSlItemName.Text = TxtItemName.Text;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        DataTable dt = new DataTable();
                        dt = BL.SelectSuppInsp("Insp", TxtGrnNo.Text, TxtItemCode.Text);
                        GrdGrnSlMain.Rows.Clear();
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdGrnSlMain.Rows.Add();
                                GrdGrnSlMain.Rows[i].Cells[0].Value = dt.Rows[i]["MfgLocationCode"].ToString();
                                GrdGrnSlMain.Rows[i].Cells[1].Value = dt.Rows[i]["BatchNo"].ToString();
                                GrdGrnSlMain.Rows[i].Cells[2].Value = dt.Rows[i]["SerialNo"].ToString();
                                GrdGrnSlMain.Rows[i].Cells[3].Value = dt.Rows[i]["BSlNo"].ToString();
                            }
                        }
                    }
                    if (dtSl.Rows.Count >= 1)
                    {
                        FillInnerGridSl(dtSl, "dtSl");
                    }
                }

            }

            e.Handled = false;

        }

        private void TxtBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCertNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "New" || StrAction == "ADD")
                {
                    if (TxtCertNo.Text != "")
                    {
                        String Tmpvar = "";
                        Tmpvar = SW.SWGetTblFld("CertNo", "SalesReturnInspHd", "SuppCode", TxtSuppCode.Text, "Accyear", TxtAccYear.Text, "CertNo", TxtCertNo.Text);
                        if (Tmpvar != "")
                        {
                            if (MessageBox.Show("This Test Certification No Already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtCertNo.Clear();
                                TxtCertNo.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSaleRetInsp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSaleRetInsp.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                    LblInsRow.Visible = true;
                }
                MinMaxValid();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSaleRetInsp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSaleRetInsp.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
                MinMaxValid();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRejReason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRejReason);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSaleRetInsp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSaleRetInsp);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmSalesReturnInsp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Quality", "Sales Return Inspection");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MinMaxValid()
        {
            try
            {
                Double TolMin = 0.00, TolMax = 0.00, Min = 0.00, Max = 0.00;
                for (int i = 0; i < GrdSaleRetInsp.RowCount - 1; i++)
                {
                    bool No;
                    for (int j = 5; j < 14; j++)
                    {
                        No = IsDouble(Convert.ToString(GrdSaleRetInsp.Rows[i].Cells[j].Value));
                        TolMin = Convert.ToDouble(GrdSaleRetInsp.Rows[i].Cells[2].Value);
                        TolMax = Convert.ToDouble(GrdSaleRetInsp.Rows[i].Cells[3].Value);
                        Min = TolMin;
                        Max = TolMax;
                        if (No == true)
                        {
                            if (Min > Convert.ToDouble(GrdSaleRetInsp.Rows[i].Cells[j].Value))
                            {
                                GrdSaleRetInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else if (Max < Convert.ToDouble(GrdSaleRetInsp.Rows[i].Cells[j].Value))
                            {
                                GrdSaleRetInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else
                            {
                                GrdSaleRetInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                                GrdSaleRetInsp.Rows[i].Cells[j].Style.BackColor = Color.White;
                            }
                        }
                        else
                        {
                            GrdSaleRetInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private bool IsDouble(String value)
        {
            Double number1;
            return Double.TryParse(value, out number1);
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtGrnDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("GRN Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtGrnDate.Text), "Inspection Date") == false)
                    {
                        TxtGrnDate.Text = "";
                        TxtGrnDate.Focus();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtBillDate.Text), "InspDt") == false)
                    {
                        TxtBillDate.Text = "";
                        TxtBillDate.Focus();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCertDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Test Certification Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtCertDate.Text), "InspDt") == false)
                    {
                        TxtCertDate.Text = "";
                        TxtCertDate.Focus();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("SalesReturnInspHd", "InspNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                        if (CmbType.Text != "")
                        {
                            StrAction = "Save";
                        }
                        else
                        {
                            MessageBox.Show("select InspectionType", SW.strCompanyName);
                            return;
                        }                
                    }
                }
                else
                {
                    if (SW.ChkReverseData("Inspection No", "Tbl_StoreInwardDt", "InspectionNo", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "", "", "Main Store Inward") == false)
                    {
                        StrAction = "Update";
                        return;
                    }

                    if (MdlAuto.StrUpate == "1")
                    {
                        MessageBox.Show("Update not allow", SW.strCompanyName);
                        return;
                    }
                    StrAction = "Update";
                }
                if (ChkInnerReasonQty() == false)
                {
                    return;
                }

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdSaleRetInsp))
                    {
                        if (Convert.ToDouble(TxtAccQty.Text) > 0)
                        {
                            string ItemType = SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text, "", "", "", "");
                            if (ItemType == "Yes")
                            {
                                if (Convert.ToDouble(TxtAccQty.Text) != Convert.ToDouble(TxtSerialNoTotal.Text))
                                {
                                    MessageBox.Show("Serial No should not be empty for this Item");
                                    return;
                                }
                            }
                        }
                        Double InspTotal = 0;
                        InspTotal = Convert.ToDouble(TxtAccQty.Text) + Convert.ToDouble(TxtCondAcptQty.Text) + Convert.ToDouble(TxtRejQty.Text);
                        if (Convert.ToDouble(TxtInspQty.Text) == Math.Round(InspTotal, 2))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                        else
                        {
                            return;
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

        private void FillGrid()
        {
            try
            {
                //GrdRecp1.Rows.Clear();
                DataTable dt = new DataTable();
                dt = BL.GETSALESRETURNINSP("Fill", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdRecp1.DataSource = dt;
                    SW.SWRowHeaderNo(GrdRecp1);
                }
                else
                {
                    GrdRecp1.DataSource = dt;
                    GrdRecp1.Refresh();
                }
                //int rows = dt.Rows.Count;
                //GrdRecp1.Rows.Clear();
                //for (int i = 0; i < rows; i++)
                //{
                //    GrdRecp1.Rows.Add();
                //    GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                //    GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                //    GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            try
            {
                //GrdRecp1.Rows.Clear();
                DataTable dt = new DataTable();
                dt = BL.GETSALESRETURNINSP("Fill1", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");

                if (dt.Rows.Count > 0)
                {
                    GrdRecp1.DataSource = dt;
                    SW.SWRowHeaderNo(GrdRecp1);
                }
                else
                {
                    GrdRecp1.DataSource = dt;
                    GrdRecp1.Refresh();
                }

                //int rows = dt.Rows.Count;
                //GrdRecp1.Rows.Clear();
                //for (int i = 0; i < rows; i++)
                //{
                //    GrdRecp1.Rows.Add();
                //    GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                //    GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                //    GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdRecp1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value) != "" || Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value) != null)
                {
                    if (GrdRecp1.CurrentCell.ColumnIndex == 0)
                    {
                        FrmSalesReturnInsp_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";


                        SW.SetFunctionalrights("Quality", "Sales Return Inspection");
                        SW.SWFormButtonStatus(this, StrAction);

                        string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value);
                        string[] no = sp.Split('/');
                        TxtInspNo.Text = no[0].Substring(no[0].Length - 8, 8);
                        TxtAccYear.Text = no[1];
                        TxtInspDate.Text = SW.SWGet_Name("InspDt", "SalesReturnInspHd", "InspNo", sp);
                        DisplayHeaderTable("SelectHd", sp);
                        DisplayDtTable("SelectDt", sp);
                        DisplayInner("SelectInner", sp);
                        DisplayInnerSl("SelectInnerSl", sp);
                        DisplayCondAcptInner("SelectCondAsptInner", sp);
                        DisplayReworkInner("SelectReworkInner", sp);
                        DisplayScrapInner("SelectScrapInner", sp);
                        DisplayMainSLInner("SelectMainSl", sp);
                        DisplaySubSLInner("SelectSubSl", sp);
                        DisplayMissingSLInner("SelectMissing", sp);
                        digit();
                        tbRecp.SelectedTab = Add;
                        TxtLocationCode.Focus();
                    }
                    else if (GrdRecp1.CurrentCell.ColumnIndex == 1)
                    {
                        FrmSalesReturnInsp_Activated("", e);
                        StrAction = "Delete";

                        SW.SetFunctionalrights("Quality", "Sales Return Inspection");
                        SW.SWFormButtonStatus(this, StrAction);


                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }

                        TxtInspNo.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value);
                        if (SW.ChkReverseData("Inspection No", "Tbl_StoreInwardDt", "InspectionNo", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "", "", "Main Store Inward"))
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value);
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.GETSALESRETURNINSP("Delete", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "", "", "", "", "", "", "", "", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtInsp1.Clear();
                                    FillGrid();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                GrdRejReason.Rows.Clear();
                                GrdSaleRetInsp.Rows.Clear();
                                TxtInsp1.Clear();
                                SW.SWCntrlsClear(this);
                                if (TxtLocationCode.Text == "")
                                {
                                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                }
                                chkRetGrn.Checked = false;
                                TxtInspBy.Text = MdlAuto.StrUserName;
                                FillGrid();
                                CodeGen();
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

        private void tbRecp_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbRecp.SelectedTab.Text == "Edit")
                {
                    Dt2.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    GrdSaleRetInsp.Rows.Clear();
                    GrdNewSLNo.Rows.Clear();
                    GrdGrnSerial.Rows.Clear();
                    FlxMissing.Rows.Count = 1;
                    FlxMissing.Rows.Count = 2;
                    DtAllocate2.Rows.Clear();
                    DtAllocate3.Rows.Clear();
                    DtAllocate4.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    TxtInspBy.Text = MdlAuto.StrUserName;
                    TxtAccQty.ReadOnly = false;
                    TxtCondAcptQty.ReadOnly = false;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Sales Return Inspection");
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    txtItem1.ForeColor = Color.Gray;
                    txtItem1.Text = "Press F1 For Help";
                    this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                    this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
                    txtSupplier1.ForeColor = Color.Gray;
                    txtSupplier1.Text = "Press F1 For Help";
                    this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                    this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
                    TxtInsp1.ForeColor = Color.Gray;
                    TxtInsp1.Text = "Press F1 For Help";
                    this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                    this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
                    txtGrn1.ForeColor = Color.Gray;
                    txtGrn1.Text = "Press F1 For Help";
                    this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                    this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                    txtLocation1.ForeColor = Color.Gray;
                    txtLocation1.Text = "Press F1 For Help";
                    this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                    this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        Dt2.Rows.Clear();
                        DtData1.Rows.Clear();
                        DTCondAcptData.Rows.Clear();
                        DTReworkData.Rows.Clear();
                        dtSl.Rows.Clear();
                        GrdRejReason.Rows.Clear();
                        GrdSaleRetInsp.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        TxtAccQty.ReadOnly = false;
                        TxtCondAcptQty.ReadOnly = false;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtInspBy.Text = MdlAuto.StrUserName;
                        digit();
                        CodeGen();
                        PnlPendingGRN.SendToBack();
                        PnlPendingGRN.Visible = false;
                        GrdNewSLNo.Rows.Clear();
                        GrdGrnSerial.Rows.Clear();
                        FlxMissing.Rows.Count = 1;
                        FlxMissing.Rows.Count = 2;
                        DtAllocate2.Rows.Clear();
                        DtAllocate3.Rows.Clear();
                        DtAllocate4.Rows.Clear();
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
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Sales Return Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    Dt2.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    GrdSaleRetInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    TxtAccQty.ReadOnly = false;
                    TxtCondAcptQty.ReadOnly = false;
                    digit();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                   /// FillGrid();
                    TxtInspBy.Text = MdlAuto.StrUserName;
                    TxtLocationCode.Focus();
                    chkRetGrn.Checked = false;
                    GrdNewSLNo.Rows.Clear();
                    GrdGrnSerial.Rows.Clear();
                    FlxMissing.Rows.Count = 1;
                    FlxMissing.Rows.Count = 2;
                    DtAllocate2.Rows.Clear();
                    DtAllocate3.Rows.Clear();
                    DtAllocate4.Rows.Clear();
                    CodeGen();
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
               
                txtItem1.ForeColor = Color.Gray;
                txtItem1.Text = "Press F1 For Help";
                this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
                txtSupplier1.ForeColor = Color.Gray;
                txtSupplier1.Text = "Press F1 For Help";
                this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
                TxtInsp1.ForeColor = Color.Gray;
                TxtInsp1.Text = "Press F1 For Help";
                this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
                txtGrn1.ForeColor = Color.Gray;
                txtGrn1.Text = "Press F1 For Help";
                this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                txtLocation1.ForeColor = Color.Gray;
                txtLocation1.Text = "Press F1 For Help";
                this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
          //TxtInsp1.Clear();
             
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtInsp1.Focus();

               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSalesReturnInsp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
               // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "SupplierInspection", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "SupplierInspection", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("INSPNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("INSPNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    TxtInsp1.Clear();
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
               
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar!=(int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("INSPNO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtInsp1.Clear();
                }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           
        }

        private void TxtInsp1_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtInsp1.Text != "")
            //    {
            //        DataTable dt = new DataTable();
            //        dt = BL.GETSALESRETURNINSP("SelectHd", TxtInsp1.Text,"","");
            //        int rows = dt.Rows.Count;
            //        GrdRecp1.Rows.Clear();
            //        for (int i = 0; i < rows; i++)
            //        {
            //            GrdRecp1.Rows.Add();
            //            GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
            //            GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
            //            GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
            //            GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("PartyName", "Tbl_CustomerHt", "PartyCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
            //            GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
            //            GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
            //            GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdRecp1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRecp1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecp1_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRecp1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_Enter(object sender, EventArgs e)
        {
            if (TxtInsp1.Text == "Press F1 For Help")
            {
                TxtInsp1.Text = "";
                TxtInsp1.ForeColor = Color.Black;
            }
        }

        private void TxtInsp1_Leave(object sender, EventArgs e)
        {
            if (TxtInsp1.Text.Length == 0)
            {
                TxtInsp1.Text = "Press F1 For Help";
                TxtInsp1.ForeColor = Color.LightGray;
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDel(DtData1);
                Double qty = Convert.ToDouble(TxtReturnParty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdRejReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdRejReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdRejReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdRejReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRejReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRejReason.Rows[i].Cells[2].Value = 0.00;
                        GrdRejReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Return To Party Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdRejReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRow2 = DtData1.NewRow();
                    DRow2["INSPNO"] = Convert.ToString(com);
                    DRow2["SLNO"] = Convert.ToInt32(i + 1);
                    DRow2["REASONCODE"] = Convert.ToString(GrdRejReason.Rows[i].Cells[0].Value);
                    DRow2["QTY"] = Convert.ToString(GrdRejReason.Rows[i].Cells[2].Value);
                    DRow2["OPCode"] = Convert.ToString(GrdRejReason.Rows[i].Cells[3].Value);
                    DRow2["OPName"] = Convert.ToString(GrdRejReason.Rows[i].Cells[4].Value);
                    DRow2["TobeProduceTo"] = Convert.ToString(GrdRejReason.Rows[i].Cells[5].Value);
                    DRow2["VendorCode"] = Convert.ToString(GrdRejReason.Rows[i].Cells[6].Value);
                    DtData1.Rows.Add(DRow2);
                    DtAllocate1 = DtData1;
                }
                GrdSaleRetInsp.Visible = true;
                SW.SWTxtBoxVisibleTrue(this);
                SW.SWLabelVisibleTrue(this);
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                GrbReason.Visible = false;
                BtnRejReason.Visible = true;
                LblDelRow.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                DTP3.Visible = true;
                DTP4.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                GrdSaleRetInsp.Visible = true;
                SW.SWTxtBoxVisibleTrue(this);
                SW.SWLabelVisibleTrue(this);
                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                GrbReason.Visible = false;
                BtnRejReason.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                DTP3.Visible = true;
                DTP4.Visible = true;
                GrdRejReason.Rows.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void BtnSlOk_Click(object sender, EventArgs e)
        {
            try
            {
                CellCalc();
                Double TotSlQty = 0;
                TotSlQty = Convert.ToDouble(TxtSlAccpQty.Text) + Convert.ToDouble(TxtSlRejQty.Text) + Convert.ToDouble(TxtSlCondAcpt.Text) + Convert.ToDouble(TxtSlRework.Text) + Convert.ToDouble(TxtSlScrap.Text);
                if (Convert.ToDouble(TxtSlQty.Text) == TotSlQty)
                {
                    InnerDataDelSl(dtSl);
                    Double qty = Convert.ToDouble(TxtRejQty.Text);
                    Double count = 0.0;
                    Double a = 0.0;
                    for (int i = 0; i < GrdRejReason.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdRejReason.Rows[i].Cells[2].Value);
                        a = a + count;
                    }

                    for (int i = 0; i < GrdGrnSlMain.RowCount - 1; i++)
                    {
                        if ((Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[4].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[5].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[6].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[7].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[8].Value) == true))
                        {
                            String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                            DRowSl = dtSl.NewRow();
                            DRowSl["InspNo"] = Convert.ToString(com);
                            // DRow2["SLNO"] = Convert.ToInt32(i + 1);
                            DRowSl["MfgLocationCode"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[0].Value);
                            DRowSl["BatchNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                            DRowSl["SerialNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[2].Value);
                            DRowSl["BSlNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[3].Value);
                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[4].Value) == true)
                            {
                                DRowSl["Accepted"] = "1";
                            }
                            else
                            {
                                DRowSl["Accepted"] = "0";
                            }


                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[5].Value) == true)
                            {
                                DRowSl["ConditionalAccepted"] = "1";
                            }
                            else
                            {
                                DRowSl["ConditionalAccepted"] = "0";
                            }

                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[6].Value) == true)
                            {
                                DRowSl["Rework"] = "1";
                            }
                            else
                            {
                                DRowSl["Rework"] = "0";
                            }

                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[7].Value) == true)
                            {
                                DRowSl["Rejected"] = "1";
                            }
                            else
                            {
                                DRowSl["Rejected"] = "0";
                            }
                            if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[8].Value) == true)
                            {
                                DRowSl["Scrap"] = "1";
                            }
                            else
                            {
                                DRowSl["Scrap"] = "0";
                            }

                            DRowSl["TotalAcceptedQty"] = TxtSlAccpQty.Text;
                            DRowSl["TotalRejQty"] = TxtSlRejQty.Text;
                            DRowSl["TotalCondiAcptQty"] = TxtSlCondAcpt.Text;
                            DRowSl["TotalReworkQty"] = TxtSlRework.Text;
                            DRowSl["SLNO"] = Convert.ToInt32(i + 1);
                            dtSl.Rows.Add(DRowSl);
                            DtAllocateSl = dtSl;
                        }
                    }
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    PnlGrnserial.Visible = false;
                    TxtAccQty.Text = TxtSlAccpQty.Text;
                    TxtCondAcptQty.Text = TxtSlCondAcpt.Text;
                    TxtReworkQty.Text = TxtSlRework.Text;
                    TxtReturnParty.Text = TxtSlRejQty.Text;
                    TxtScrub.Text = TxtSlScrap.Text;
                    TxtRejQty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)).ToString();
                }
                else
                {
                    MessageBox.Show("Selected Quantity is not equal with Total Quantity", SW.strCompanyName);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }


        }

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            groupBox1.Visible = true;
            groupBox2.Visible = true;
            groupBox3.Visible = true;
            PnlGrnserial.Visible = false;
            PnlGrnserial.SendToBack();
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {
                    GrdGrnSlMain.Rows[i].Cells[4].Value = true;
                    GrdGrnSlMain.Rows[i].Cells[5].Value = false;
                    GrdGrnSlMain.Rows[i].Cells[6].Value = false;
                    GrdGrnSlMain.Rows[i].Cells[7].Value = false;
                }
                CellCalc();
            }
            else
            {
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {
                    GrdGrnSlMain.Rows[i].Cells[4].Value = false;
                }
                CellCalc();
            }
        }

        private void GrdGrnSlMain_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            CellCalc();
        }
        private void GrdGrnSlMain_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            int count = 0;
            int count1 = 0;
            int count2 = 0;
            int count3 = 0;
            for (int k = 0; k < GrdGrnSlMain.Rows.Count - 1; k++)
            {
                if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[4].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[4].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[4].Value) == true)
                    {
                        count++;
                    }
                }              

                else if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[5].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[5].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[5].Value) == true)
                    {
                        count1++;
                    }
                }

                else if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[6].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[6].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[6].Value) == true)
                    {
                        count2++;
                    }
                }

                else if (Convert.ToInt32(GrdGrnSlMain.Rows[k].Cells[7].Value) == 1)
                {
                    GrdGrnSlMain.Rows[k].Cells[7].Value = true;
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[7].Value) == true)
                    {
                        count3++;
                    }
                }
                else
                {
                    GrdGrnSlMain.Rows[k].Cells[4].Value = false;
                    GrdGrnSlMain.Rows[k].Cells[5].Value = false;
                    GrdGrnSlMain.Rows[k].Cells[6].Value = false;
                    GrdGrnSlMain.Rows[k].Cells[7].Value = false;
                }
                TxtSlAccpQty.Text = count.ToString();
                TxtSlRejQty.Text = count3.ToString();
                TxtSlCondAcpt.Text = count1.ToString();
                TxtSlRework.Text = count2.ToString();
            }
        }

        private void GrdGrnSlMain_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            //for (int i = 0; i < GrdGrnSlMain.Rows.Count; i++)
            //{
            // if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[5].Value) == true)

            if (GrdGrnSlMain.CurrentCell.ColumnIndex == 4 || GrdGrnSlMain.CurrentCell.ColumnIndex == 5 || GrdGrnSlMain.CurrentCell.ColumnIndex == 6 || GrdGrnSlMain.CurrentCell.ColumnIndex == 7 || GrdGrnSlMain.CurrentCell.ColumnIndex == 8)
            {
                if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[5].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[8].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[4].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[8].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[6].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[8].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[7].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[8].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[8].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                }
            }
            CellCalc();

        }

        private void GrdGrnSlMain_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrnSlMain);
        }

        private void GrdGrnSlMain_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrnSlMain);
        }

        private void CellCalc()
        {

            int count = 0;
            int count1 = 0;
            int count2 = 0;
            int count3 = 0;
            int count4 = 0;
            for (int k = 0; k < GrdGrnSlMain.Rows.Count - 1; k++)
            {
                if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[4].Value) == true)
                {
                    count++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[5].Value) == true)
                {
                    count1++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[6].Value) == true)
                {
                    count2++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[7].Value) == true)
                {
                    count3++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[8].Value) == true)
                {
                    count4++;
                }

                TxtSlAccpQty.Text = count.ToString();
                TxtSlRejQty.Text = count3.ToString();
                TxtSlCondAcpt.Text =  count1.ToString();
                TxtSlRework.Text = count2.ToString();
                TxtSlScrap.Text = count4.ToString();
            }
        }

        private void TxtSlAccpQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSlAccpQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSlRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSlRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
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

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(label10, LblHelp, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
            CodeGen();
        }

        private void TxtRecdQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtInspQty.Text.ToString() == "")
                {
                    TxtInspQty.Text = "0";
                }
                if (TxtGRNQty.Text != "")
                {
                    if (Convert.ToDouble(TxtGRNQty.Text) < Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Accepted Quantity should not be greater then Received Quantity", SW.strCompanyName);
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtInspQty.Focus();
                        return;
                    }
                    else
                    {
                        Double PndGRN;
                        PndGRN = Convert.ToDouble(TxtGRNQty.Text) - Convert.ToDouble(TxtInspQty.Text);
                        TxtPendingGrn.Text = Math.Round(PndGRN,2).ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnPending_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        TxtGrpCode.Clear();
                        TxtGrpName.Clear();
                        TxtsItemName.Clear();
                        TxtSItemCode.Clear();
                        PendingGRNFill();
                    }
                    else
                    {
                        MessageBox.Show("Please select location code", SW.strCompanyName);
                    }
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PendingGRNFill()
        {
            PnlPendingGRN.Visible = true;

            PnlPendingGRN.BringToFront();
            DataTable DTPndGRn = new DataTable();
            //if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked==true)
            //{
            //    DTPndGRn = BL.GETSALESRETURNINSP("FillPendingRetGRN", TxtLocationCode.Text, "", "", "", "", "", "", "", "", "");
            //}
            if (MdlAuto.StrSelectedTab == 0)
            {
                DTPndGRn = BL.GETSALESRETURNINSP("FillPendingGRN", TxtLocationCode.Text, "", "", "", "", "", "", "", "", "", "", "");
            }
            else if (MdlAuto.StrSelectedTab == 1)
            {
                DTPndGRn = BL.GETSALESRETURNINSP("FillPendingGRNAdmin", TxtLocationCode.Text, "", "", "", "", "", "", "", "", "", "", "");
            }
            GrdPndGRN.Rows.Clear();
            for (int i = 0; i < DTPndGRn.Rows.Count; i++)
            {
                GrdPndGRN.Rows.Add();
                GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
            }
        }

        private void GrdPndGRN_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPndGRN);
        }

        private void GrdPndGRN_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdPndGRN.CurrentCell.ColumnIndex == 10 && Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value) != "")
            {
                PnlPendingGRN.Visible = false;
                PnlPendingGRN.SendToBack();
                TxtSuppCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value);
                TxtSuppName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[3].Value);

                TxtGrnNo.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value);
                TxtGrnDate.Text = (Convert.ToDateTime(GrdPndGRN.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy"));
                TxtGroupCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value);
                TxtItemCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value);
                TxtItemName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[6].Value);
                TxtGRNQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                TxtPendingGrn.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[9].Value);
                //TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItem", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value), "", "", "", "");
                TxtUom.Text = SW.SWGet_Name("Uom", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value));

                
                //TxtAccptQty.Text = SW.SWGet_NameTwo("ReceivedQty", "Tbl_SupGrnDt", "GrnNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar2);
                // TxtRejQty.Text = SW.SWGet_NameTwo("RejectedQty", "Tbl_SupGrnDt", "GrnNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar2);
                TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value));
                TxtBillNo.Text = SW.SWGet_Name("DCNo", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value));
                if (Convert.ToString(SW.SWGet_Name("DCDate", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[1].Value))) == "")
                {
                    TxtBillDate.Text = "";
                }
                else
                {
                    TxtBillDate.Text = Convert.ToDateTime(SW.SWGet_Name("DCDate", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value))).ToString("dd/MM/yyyy");
                }
                GrdSaleRetInsp.Rows.Clear();
                DisplayMaterial(Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value), Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value));

                digit();
            }
        }

        private void TxtSearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((int)e.KeyCode == (int)Keys.Down)
                {
                    if (GrdPndGRN.Rows.Count > 0)
                    {
                        GrdPndGRN.Focus();
                        GrdPndGRN.Rows[0].Selected = true;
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

        private void TxtSearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar == 13)
                {
                    if (GrdPndGRN.Rows.Count > 0)
                    {
                        SetDispVar();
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

        protected void SetDispVar()
        {
            if (GrdPndGRN.Rows.Count > 0 && GrdPndGRN.SelectedCells.Count > 0)
            {
                GrdPndGRN.CurrentRow.Cells[0].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[0].Value);
                if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                {
                    GrdPndGRN.CurrentRow.Cells[1].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[1].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                {
                    GrdPndGRN.CurrentRow.Cells[2].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[2].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                {
                    GrdPndGRN.CurrentRow.Cells[3].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[3].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                {
                    GrdPndGRN.CurrentRow.Cells[4].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[4].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                {
                    GrdPndGRN.CurrentRow.Cells[5].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[5].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                {
                    GrdPndGRN.CurrentRow.Cells[6].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[6].Value);
                }
                //selFlag = true;
            }
        }

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSearch.Text != "")
            //    {
            //        AddPndGRNList();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        protected void AddPndGRNList()
        {
            if (TxtSItemCode.Text == "" && TxtGrpCode.Text == "")
            {
                //if (chkRetGrn.Checked == true)
                //{
                //    SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                //}
                //else if (chkRetGrn.Checked == false)
                {
                    SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,a.ReceivedQty,a.QTY from ViwSalesReturnPnd a  where  a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.CustomerName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                }
                if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                {
                    if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                    }
                }
                else
                {
                    if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                }

                SqlDataAdapter da = default(SqlDataAdapter);
                DataSet ds = new DataSet();
                SqlConnection co = SW.SwotConnection();
                da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                da.Fill(ds, "ListItems");
                if (ds.Tables[0].Rows.Count > 0)
                {
                    LblNoRecordFound.Visible = false;
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();                      
                        GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                    }
                }
                else
                {
                    GrdPndGRN.Rows.Clear();
                    LblNoRecordFound.Visible = true;
                }
                TxtSearch.Focus();
            }
            else
            {
                if (TxtGrpCode.Text != "" && TxtSItemCode.Text =="")
                {
                    //if (chkRetGrn.Checked == true)
                    //{
                    //    SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                    //}
                    //else if (chkRetGrn.Checked == false)
                    {
                        SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,a.ReceivedQty,a.QTY from ViwSalesReturnPnd a, ViwItemDetails c  where a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                    }
                 
                    if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                        }
                    }
                    else
                    {
                        if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                        else
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                    }

                    SqlDataAdapter da = default(SqlDataAdapter);
                    DataSet ds = new DataSet();
                    SqlConnection co = SW.SwotConnection();
                    da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                    da.Fill(ds, "ListItems");
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        GrdPndGRN.Rows.Clear();
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            GrdPndGRN.Rows.Add();
                            GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                            GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                        }
                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                else if(TxtSItemCode.Text !="" && TxtGrpCode.Text =="")
                    {
                        //if (chkRetGrn.Checked == true)
                        //{
                        //    SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        //}
                        //else if (chkRetGrn.Checked == false)
                        {
                            SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwSalesReturnPnd a, ViwItemDetails c  where a.ItemCode=c.ItemCode and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        }

                    if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                        }
                    }
                    else
                    {
                        if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                        else
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                    }

                    SqlDataAdapter da = default(SqlDataAdapter);
                    DataSet ds = new DataSet();
                    SqlConnection co = SW.SwotConnection();
                    da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                    da.Fill(ds, "ListItems");
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        GrdPndGRN.Rows.Clear();
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            GrdPndGRN.Rows.Add();
                            GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();                          
                            GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                            GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                        }
                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                 else if(TxtSItemCode.Text !="" && TxtGrpCode.Text !="")
                    {

                        //if (chkRetGrn.Checked == true)
                        //{
                        //    SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        //}
                        //else if (chkRetGrn.Checked == false)
                        {
                            SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,a.ReceivedQty,a.QTY from ViwSalesReturnPnd a, ViwItemDetails c  where a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        }
                     
                    if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                        }
                    }
                    else
                    {
                        if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                        else
                        {
                            if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                            {
                                MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                            {
                                MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                            {
                                MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                            {
                                MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                            {
                                MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                            else
                            {
                                MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                            }
                        }
                    }

                    SqlDataAdapter da = default(SqlDataAdapter);
                    DataSet ds = new DataSet();
                    SqlConnection co = SW.SwotConnection();
                    da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                    da.Fill(ds, "ListItems");
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        GrdPndGRN.Rows.Clear();
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            GrdPndGRN.Rows.Add();
                            GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();                        
                            GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                            GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                        }
                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                    
            }

        }

        private void BtnPndGRN_Click(object sender, EventArgs e)
        {
            TxtSearch.Clear();
            TxtGrpCode.Clear();
            TxtGrpName.Clear();
            TxtSItemCode.Clear();
            TxtsItemName.Clear();

            //if (chkRetGrn.Checked == true)
            //{
            //    SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
            //}
            //else if (chkRetGrn.Checked == false)
            {
                SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,a.ReceivedQty,a.QTY from ViwSalesReturnPnd a  where a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
            }
            
            if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
            {
                if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                {
                    MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                }
                else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                {
                    MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                }
                else
                {
                    MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                }
            }
            else
            {
                if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                {
                    if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                    {
                        MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                    {
                        MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                    {
                        MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                }
                else
                {
                    if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                    {
                        MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                    {
                        MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                    {
                        MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                }
            }

            SqlDataAdapter da = default(SqlDataAdapter);
            DataSet ds = new DataSet();
            SqlConnection co = SW.SwotConnection();
            da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
            da.Fill(ds, "ListItems");
            if (ds.Tables[0].Rows.Count > 0)
            {
                LblNoRecordFound.Visible = false;
                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                    //if (chkRetGrn.Checked == true)
                    //{
                    //    GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["Qty"].ToString();
                    //}
                    //else
                    {
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                    }
                    GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                }
            }
            else
            {
                GrdPndGRN.Rows.Clear();
                LblNoRecordFound.Visible = true;
            }
            TxtSearch.Focus();
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPendingGRN.Visible = false;
            PnlPendingGRN.SendToBack();
        }

        private void BtnIssueOK_Click(object sender, EventArgs e)
        {
            Double RejectionQty = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text);
            TxtRejQty.Text = RejectionQty.ToString();
        }

        private void TxtPendingGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPendingGrn.Text), e);
        }

        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //DataTable dta = new DataTable();
                //string slapllicable = "";
                //dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
                //if (dta.Rows.Count > 0)
                //{
                //    slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
                //}
                //if (slapllicable == "Yes")
                //{
                //    e.Handled = true;
                //}
                //else
                {
                    SW.SWNumeric(Convert.ToString(TxtAccQty.Text), e);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCondAcptQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            //DataTable dta = new DataTable();
            //string slapllicable = "";
            //dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
            //if (dta.Rows.Count > 0)
            //{
            //    slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
            //}
            //if (slapllicable == "Yes")
            //{
            //    e.Handled = true;
            //}
            //else
            {
                SW.SWNumeric(Convert.ToString(TxtCondAcptQty.Text), e);
            }
        }

        private void TxtCondAcptQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtCondAcptQty.Text != "")
            {
                if (Convert.ToDouble(TxtCondAcptQty.Text) > 0)
                {
                    BtnCondQtyReason.Enabled = true;
                }
                else
                {
                    BtnCondQtyReason.Enabled = false;
                }
            }
        }

        private void TxtInspQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtInspQty.Text != "")
            {
                if (Convert.ToDouble(TxtInspQty.Text) > 0)
                {
                    TxtAccQty.Text = TxtInspQty.Text;
                    TxtCondAcptQty.Text = "0";
                    TxtReworkQty.Text = "0";
                    TxtReturnParty.Text = "0";
                    TxtRejQty.Text = "0";
                }
            }
        }

        private void TxtAccQty_Validated(object sender, EventArgs e)
        {
            if (TxtAccQty.Text != "")
            {
                digit();
                Double DeviationSum = 0;
                if (TxtCondAcptQty.Text != "")
                {
                    if (TxtAccQty.Text != "")
                    {
                        if (Convert.ToDouble(TxtAccQty.Text) > Convert.ToDouble(TxtCondAcptQty.Text))
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)),2).ToString();
                            TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)),2).ToString();
                        }
                        else
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)),2).ToString();
                            TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)),2).ToString();
                        }
                    }
                    
                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtCondAcptQty.Text))
                    {
                        DeviationSum = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text);

                        if (Convert.ToDouble(TxtAccQty.Text) > DeviationSum)
                        {
                            MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty : Balance Issue Qty is - '" + DeviationSum + "'", SW.strCompanyName);
                            TxtAccQty.Text = Math.Round(DeviationSum,2).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty", SW.strCompanyName);
                        TxtAccQty.Clear();
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtAccQty.Text) > Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty :Issue Qty is - '" + TxtInspQty.Text + "'", SW.strCompanyName);
                        TxtAccQty.Text = TxtInspQty.Text;
                    }
                }
            }
        }

        private void TxtReturnParty_KeyPress(object sender, KeyPressEventArgs e)
        {
            DataTable dta = new DataTable();
            string slapllicable = "";
            dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
            if (dta.Rows.Count > 0)
            {
                slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
            }
            if (slapllicable == "Yes")
            {
                e.Handled = true;
            }
            else
            {
                SW.SWNumeric(Convert.ToString(TxtReturnParty.Text), e);
            }
        }

        private void TxtReturnParty_Validated(object sender, EventArgs e)
        {
            //if (TxtReturnParty.Text != "")
            //{
            //    digit();
            //    Double Rework = 0;
            //    if (TxtReworkQty.Text != "")
            //    {
            //        if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtReworkQty.Text))
            //        {
            //            Rework = Convert.ToDouble(TxtRejQty.Text) - (Convert.ToDouble(TxtReworkQty.Text) + Convert.ToDouble(TxtScrub.Text));
            //            if (Convert.ToDouble(TxtReturnParty.Text) > Rework)
            //            {
            //                MessageBox.Show("Return To Party Qty Should not Greater Then Rejection Qty : Balance Rejection Qty is - '" + Rework + "'", SW.strCompanyName);
            //                TxtReturnParty.Text = Math.Round(Rework,2).ToString();
            //            }
            //        }
            //        else
            //        {
            //            MessageBox.Show("Return To Party Qty Should not Greater Then Rejection Qty", SW.strCompanyName);
            //            TxtReturnParty.Text = "0";
            //        }
            //    }
            //    else
            //    {
            //        if (Convert.ToDouble(TxtReturnParty.Text) > Convert.ToDouble(TxtRejQty.Text))
            //        {
            //            MessageBox.Show("Return To Party Qty Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
            //            TxtReturnParty.Text = TxtRejQty.Text;
            //        }
            //    }
            //    TxtScrub.Text = Math.Round(Convert.ToDouble(TxtRejQty.Text) - (Convert.ToDouble(TxtReturnParty.Text) + Convert.ToDouble(TxtReworkQty.Text)), 2).ToString();
            //}
        }

        private void TxtReworkQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            //DataTable dta = new DataTable();
            //string slapllicable = "";
            //dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
            //if (dta.Rows.Count > 0)
            //{
            //    slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
            //}
            //if (slapllicable == "Yes")
            //{
            //    e.Handled = true;
            //}
            //else
            {
                SW.SWNumeric(Convert.ToString(TxtReworkQty.Text), e);
            }
        }

        private void TxtReworkQty_Validated(object sender, EventArgs e)
        {
            if (TxtReworkQty.Text != "")
            {
                digit();
                Double ReturnParty = 0;
                if (TxtReturnParty.Text != "")
                {
                    if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtReworkQty.Text))
                    {
                        ReturnParty = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text);

                        if (Convert.ToDouble(TxtReworkQty.Text) > ReturnParty)
                        {
                            MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty : Rejection Qty is - '" + ReturnParty + "'", SW.strCompanyName);
                            TxtScrapQty.Text = Math.Round(ReturnParty,2).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty", SW.strCompanyName);
                        TxtReworkQty.Text = "0";
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtReworkQty.Text) > Convert.ToDouble(TxtRejQty.Text))
                    {
                        MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
                        TxtReworkQty.Text = TxtRejQty.Text;
                    }
                    TxtScrapQty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)),2).ToString();
                }
            }
        }

        private void BtnAcptReason_Click(object sender, EventArgs e)
        {
            if (float.Parse(TxtAccQty.Text.Trim()) > 0)
            {
                //groupBox1.Visible = false;
                //groupBox2.Visible = false;
                //groupBox3.Visible = false;
                //PnlCondAcptQty.Visible = false;
                //PnlReworkQty.Visible = false;
                //GrbReason.Visible = false;
                PnlAcceptQty.Visible = true;
                PnlAcceptQty.BringToFront();
                //GrdSaleRetInsp.Visible = false;
                //SW.SWTxtBoxVisibleFalse(this);
                //SW.SWLabelVisibleFalse(this);
                //BtnRejReason.Visible = false;
                //LblDelRow.Visible = false;
                //GrdSaleRetInsp.Visible = false;
                //DTP1.Visible = false;
                //DTP2.Visible = false;
                //DTP3.Visible = false;
                //DTP4.Visible = false;
                TxtAcptQty.Text = TxtAccQty.Text;
                TxtAcptGRNNo.Text = TxtGrnNo.Text;
                TxtAcptGRNDt.Text = TxtGrnDate.Text;
                TxtAcptInspNo.Text = TxtInspNo.Text;
                TxtAcptInspDt.Text = TxtInspDate.Text;
                GrdAcceptReason.Rows[0].Cells[0].Selected = true;
                GrdAcceptReason.CurrentCell = GrdAcceptReason.Rows[0].Cells[0];
            }
            if (DtData1.Rows.Count >= 1)
            {
                FillInnerGrid(DtData1, "DtData1");
            }
        }

        private void BtnCondQtyReason_Click(object sender, EventArgs e)
        {
            if (float.Parse(TxtCondAcptQty.Text.Trim()) > 0)
            {
                //groupBox1.Visible = false;
                //groupBox2.Visible = false;
                //groupBox3.Visible = false;
                //PnlReworkQty.Visible = false;
                //GrbReason.Visible = false;
                //PnlAcceptQty.Visible = false;
                PnlCondAcptQty.Visible = true;
                PnlCondAcptQty.BringToFront();
                //GrdSaleRetInsp.Visible = false;
                //SW.SWTxtBoxVisibleFalse(this);
                //SW.SWLabelVisibleFalse(this);
                //BtnRejReason.Visible = false;
                //LblDelRow.Visible = false;
                //GrdSaleRetInsp.Visible = false;
                //DTP1.Visible = false;
                //DTP2.Visible = false;
                //DTP3.Visible = false;
                //DTP4.Visible = false;
                TxtCondQty.Text = TxtCondAcptQty.Text;
                TxtCondGRNNo.Text = TxtGrnNo.Text;
                TxtCondGRNDt.Text = TxtGrnDate.Text;
                TxtCondInspNo.Text = TxtInspNo.Text;
                TxtCondInspDt.Text = TxtInspDate.Text;
                GrdCondReason.Rows[0].Cells[0].Selected = true;
                GrdCondReason.CurrentCell = GrdCondReason.Rows[0].Cells[0];
            }
            if (DTCondAcptData.Rows.Count >= 1)
            {
                FillCondAcptInnerGrid(DTCondAcptData, "DTCondAcptData");
            }
            
        }

        private void GrdAcceptReason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdAcceptReason);
        }

        private void BtnRewrk_Click(object sender, EventArgs e)
        {
            if (float.Parse(TxtReworkQty.Text.Trim()) > 0)
            {
                //groupBox1.Visible = false;
                //groupBox2.Visible = false;
                //groupBox3.Visible = false;
                //PnlCondAcptQty.Visible = false;
                //GrbReason.Visible = false;
                //PnlAcceptQty.Visible = false;
                PnlReworkQty.Visible = true;
                PnlReworkQty.BringToFront();
                //GrdSaleRetInsp.Visible = false;
                //SW.SWTxtBoxVisibleFalse(this);
                //SW.SWLabelVisibleFalse(this);
                //BtnRejReason.Visible = false;
                //LblDelRow.Visible = false;
                //DTP1.Visible = false;
                //DTP2.Visible = false;
                //DTP3.Visible = false;
                //DTP4.Visible = false;
                TxtReworkResQty.Text = TxtReworkQty.Text;
                TxtReworkGrnNo.Text = TxtGrnNo.Text;
                TxtReworkGrnDt.Text = TxtGrnDate.Text;
                TxtReworkInspNo.Text = TxtInspNo.Text;
                TxtReworkInspDt.Text = TxtInspDate.Text;
                GrdReworkReason.Rows[0].Cells[0].Selected = true;
                GrdReworkReason.CurrentCell = GrdReworkReason.Rows[0].Cells[0];
            }
            if (DTReworkData.Rows.Count >= 1)
            {
                FillReworkInnerGrid(DTReworkData, "DtReworkData");
            }
        }

        private void GrdCondReason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCondReason);
        }

        private void BtnCondOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerCondAcptDataDel(DTCondAcptData);
                Double qty = Convert.ToDouble(TxtCondQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdCondReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdCondReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdCondReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdCondReason.Rows[i].Cells[2].Value = 0.00;
                        GrdCondReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Condition Accepted Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdCondReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRowCondAcpt = DTCondAcptData.NewRow();
                    DRowCondAcpt["CondAcptINSPNO"] = Convert.ToString(com);
                    DRowCondAcpt["CondAcptSLNO"] = Convert.ToInt32(i + 1);
                    DRowCondAcpt["CondAcptREASONCODE"] = Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value);
                    DRowCondAcpt["CondAcptQTY"] = Convert.ToString(GrdCondReason.Rows[i].Cells[2].Value);
                    DTCondAcptData.Rows.Add(DRowCondAcpt);
                    DTCondAcptAllocate = DTCondAcptData;
                }

                PnlCondAcptQty.Visible = false;
                PnlCondAcptQty.SendToBack();

            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCondCancel_Click(object sender, EventArgs e)
        {
            PnlCondAcptQty.Visible = false;
            PnlCondAcptQty.SendToBack();
            GrdCondReason.Rows.Clear();
        }

        private void BtnAcceptOK_Click(object sender, EventArgs e)
        {
            try
            {
                InnerAcptDataDel(DTAcptData);
                Double qty = Convert.ToDouble(TxtAccQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdAcceptReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdAcceptReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdAcceptReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdAcceptReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdAcceptReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdAcceptReason.Rows[i].Cells[2].Value = 0.00;
                        GrdAcceptReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rejected Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdAcceptReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRowAcpt = DTAcptData.NewRow();
                    DRowAcpt["AcptINSPNO"] = Convert.ToString(com);
                    DRowAcpt["AcptSLNO"] = Convert.ToInt32(i + 1);
                    DRowAcpt["AcptREASONCODE"] = Convert.ToString(GrdAcceptReason.Rows[i].Cells[0].Value);
                    DRowAcpt["AcptQTY"] = Convert.ToString(GrdAcceptReason.Rows[i].Cells[2].Value);
                    DTAcptData.Rows.Add(DRowAcpt);
                    DTAcptAllocate = DTAcptData;
                }
                PnlAcceptQty.Visible = false;
                PnlAcceptQty.SendToBack();
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void BtnAcceptCancel_Click(object sender, EventArgs e)
        {
            PnlAcceptQty.Visible = false;
            PnlAcceptQty.SendToBack();
            GrdAcceptReason.Rows.Clear();
        }

        private void TxtAccQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtAccQty.Text != "")
            {
                if (Convert.ToDouble(TxtAccQty.Text) > 0)
                {
                    TxtCondAcptQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                    string ItemType = SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text, "", "", "", "");
                    if (ItemType == "Yes")
                    {
                        BtnSerialNo.Enabled = true;
                    }
                }
                else
                {
                    BtnSerialNo.Enabled = false;
                }
            }
        }

        private void TxtCondAcptQty_Validated(object sender, EventArgs e)
        {
            if (TxtCondAcptQty.Text != "")
            {
                digit();
                Double AccQty = 0;
                if (TxtAccQty.Text != "")
                {
                    if (TxtCondAcptQty.Text != "")
                    {
                        if (Convert.ToDouble(TxtAccQty.Text) > Convert.ToDouble(TxtCondAcptQty.Text))
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)),2).ToString();
                            TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)),2).ToString();
                        }
                        else
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)),2).ToString();
                            TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)),2).ToString();
                        }
                    }
                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtAccQty.Text))
                    {
                        AccQty = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text);

                        if (Convert.ToDouble(TxtCondAcptQty.Text) > AccQty)
                        {
                            MessageBox.Show("Deviation Qty Should not Greater Then Issue Qty : Balance Issue Qty is - '" + AccQty + "'", SW.strCompanyName);
                            TxtCondAcptQty.Text = Math.Round(AccQty,2).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Deviation Qty Should not Greater Then Issue Qty", SW.strCompanyName);
                        TxtCondAcptQty.Clear();
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtCondAcptQty.Text) > Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Deviation Qty Should not Greater Then Issue Qty :Issue Qty is - '" + TxtInspQty.Text + "'", SW.strCompanyName);
                        TxtCondAcptQty.Text = TxtInspQty.Text;
                    }
                }
            }
        }

        private void TxtReworkQty_TextChanged(object sender, EventArgs e)
        {
            digit();
            if (TxtReworkQty.Text !="")
            {
                if (Convert.ToDouble(TxtReworkQty.Text) > 0)
                {
                    BtnRewrk.Enabled = true;
                    TxtScrapQty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)), 2).ToString();
                }
                else
                {
                    BtnRewrk.Enabled = false;
                }
            }
        }

        private void BtnReworkOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerReworkDataDel(DTReworkData);
                Double qty = Convert.ToDouble(TxtReworkQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdReworkReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdReworkReason.Rows[i].Cells[4].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdReworkReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdReworkReason.Rows[i].Cells[4].Value = 0.00;
                        GrdReworkReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rework Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdReworkReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRowRework = DTReworkData.NewRow();
                    DRowRework["ReworkINSPNO"] = Convert.ToString(com);
                    DRowRework["ReworkSLNO"] = Convert.ToInt32(i + 1);
                    DRowRework["OPCode"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value);
                    DRowRework["OPName"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[1].Value);
                    DRowRework["ReworkREASONCODE"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[2].Value);
                    DRowRework["ReworkQTY"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[4].Value);
                    DRowRework["TobeProduceTo"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[5].Value);
                    DRowRework["VendorCode"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[6].Value);
                    DTReworkData.Rows.Add(DRowRework);
                    DTReworkAllocate = DTReworkData;
                }

                PnlReworkQty.Visible = false;
                PnlReworkQty.SendToBack();
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void BtnReworkCancel_Click(object sender, EventArgs e)
        {
            PnlReworkQty.Visible = false;
            PnlReworkQty.SendToBack();
            GrdReworkReason.Rows.Clear();
        }

        private void GrdReworkReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdReworkReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("OPCODE");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdReworkReason.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("ReworkREASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdReworkReason.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("VendorCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdReworkReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdReworkReason);
                    InnerReworkDataDelF2(DTReworkData, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdReworkReason.Rows.Insert(GrdReworkReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdReworkReason);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdReworkReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                {
                    LblRWF1.Visible = false;
                }
                if (GrdReworkReason.RowCount > 1)
                {
                    LblRWF3.Visible = true;
                }
                else
                {
                    LblRWF3.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdReworkReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                {
                    LblRWF1.Visible = true;
                }
                if (GrdReworkReason.RowCount > 1)
                {
                    LblRWF2.Visible = true;
                }
                else
                {
                    LblRWF2.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdReworkReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReworkReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("OPCODE");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
                else if (GrdReworkReason.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("ReworkREASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
                else if (GrdReworkReason.CurrentCell.ColumnIndex == 6)
                {
                    Callsearch("VendorCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCondReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCondReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("CondAcptREASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdCondReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdCondReason);
                    InnerCondAcptDataDelF2(DTCondAcptData, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCondReason.Rows.Insert(GrdCondReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCondReason);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCondReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    LBLCondF1.Visible = false;
                }
                if (GrdCondReason.RowCount > 1)
                {
                    LblCondF3.Visible = true;
                }
                else
                {
                    LblCondF3.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdCondReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    LBLCondF1.Visible = true;
                }
                if (GrdCondReason.RowCount > 1)
                {
                    LblCondF2.Visible = true;
                }
                else
                {
                    LblCondF2.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdCondReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("CondAcptREASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAcceptReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAcceptReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdAcceptReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("REASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String REASONCODE;
                    REASONCODE = Convert.ToString(GrdAcceptReason.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdAcceptReason);
                    InnerAcptDataDelF2(DtData1, REASONCODE);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAcceptReason.Rows.Insert(GrdAcceptReason.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAcceptReason);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtReturnParty_TextChanged(object sender, EventArgs e)
        {
            if (TxtReturnParty.Text != "")
            {
                if (Convert.ToDouble(TxtReturnParty.Text) > 0)
                {
                    BtnRejReason.Enabled = true;
                }
                else
                {
                    BtnRejReason.Enabled = false;
                }
            }
        }

        private bool ChkInnerReasonQty()
        {
            bool ChkQty = true;

            if (Convert.ToDouble(TxtCondAcptQty.Text) > 0)
            {
                if (DTCondAcptData.Rows.Count > 0)
                {
                    ChkQty = true;
                }
                else
                {
                    ChkQty = false;
                    if (MessageBox.Show("Conditional Accepted Quantity Reason Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        PnlCondAcptQty.Visible = true;
                        PnlCondAcptQty.BringToFront();
                        TxtCondQty.Text = TxtCondAcptQty.Text;
                        TxtCondGRNNo.Text = TxtGrnNo.Text;
                        TxtCondGRNDt.Text = TxtGrnDate.Text;
                        TxtCondInspNo.Text = TxtInspNo.Text;
                        TxtCondInspDt.Text = TxtInspDate.Text;
                        GrdCondReason.Rows[0].Cells[0].Selected = true;
                        GrdCondReason.CurrentCell = GrdCondReason.Rows[0].Cells[0];
                    }
                    return ChkQty;  
                }
            }
            if (Convert.ToDouble(TxtReworkQty.Text) > 0)
            {
                if (DTReworkData.Rows.Count > 0)
                {
                    ChkQty = true;
                }
                else
                {
                    ChkQty = false;
                    if (MessageBox.Show("Rework Quantity Reason Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        PnlReworkQty.Visible = true;
                        PnlReworkQty.BringToFront();
                        TxtReworkResQty.Text = TxtReworkQty.Text;
                        TxtReworkGrnNo.Text = TxtGrnNo.Text;
                        TxtReworkGrnDt.Text = TxtGrnDate.Text;
                        TxtReworkInspNo.Text = TxtInspNo.Text;
                        TxtReworkInspDt.Text = TxtInspDate.Text;
                        GrdReworkReason.Rows[0].Cells[0].Selected = true;
                        GrdReworkReason.CurrentCell = GrdReworkReason.Rows[0].Cells[0];
                    }
                    return ChkQty;
                }
            }
            if (Convert.ToDouble(TxtReturnParty.Text) > 0)
            {
                if (DtData1.Rows.Count > 0)
                {
                    ChkQty = true;
                }
                else
                {
                    ChkQty = false;
                    if (MessageBox.Show("Return To Party Quantity Reason Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        GrbReason.Visible = true;
                        TxtInnRejQty.Text = TxtReturnParty.Text;
                        TxtInnGrnNo.Text = TxtGrnNo.Text;
                        txtInnGrnDt.Text = TxtGrnDate.Text;
                        TxtInnInsNo.Text = TxtInspNo.Text;
                        TxtInnInsDt.Text = TxtInspDate.Text;
                        GrdRejReason.Rows[0].Cells[0].Selected = true;
                        GrdRejReason.CurrentCell = GrdRejReason.Rows[0].Cells[0];
                        GrbReason.BringToFront();
                    }
                    return ChkQty;
                }
            }
            if (Convert.ToDouble(TxtScrub.Text) > 0)
            {
                if (DTScrapData.Rows.Count > 0)
                {
                    ChkQty = true;
                }
                else
                {
                    ChkQty = false;
                    if (MessageBox.Show("Scrap Quantity Reason Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        GrpScrap.Visible = true;
                        GrpScrap.BringToFront();
                        TxtScrapQty.Text = TxtScrub.Text;
                        TxtScrapSRNo.Text = TxtGrnNo.Text;
                        TxtScrapSRDt.Text = TxtGrnDate.Text;
                        TxtScrapInspNo.Text = TxtInspNo.Text;
                        TxtScrapInspDt.Text = TxtInspDate.Text;
                        GrdScrapreason.Rows[0].Cells[0].Selected = true;
                        GrdScrapreason.CurrentCell = GrdScrapreason.Rows[0].Cells[0];
                    }
                    return ChkQty;
                }
            }


            return ChkQty;
        }

        private void TxtInspDate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGrpName_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtGrpName_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtsItemName_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtsItemName_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtGrpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("selectGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("selectGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("selectItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("selectItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_TextChanged(object sender, EventArgs e)
        {
            if (TxtsItemName.Text == "")
            {
                DataTable DTPndGRn1 = new DataTable();

                //if (chkRetGrn.Checked == true)
                //{
                //    DTPndGRn1 = BL.GETSALESRETURNINSP("FillPendingRetGrnGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                //}
                //if (chkRetGrn.Checked == false)
                {
                    DTPndGRn1 = BL.GETSALESRETURNINSP("FillPendingGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                }

                GrdPndGRN.Rows.Clear();
              
                for (int i = 0; i < DTPndGRn1.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn1.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn1.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn1.Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn1.Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn1.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn1.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn1.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn1.Rows[i]["CustomerPartNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn1.Rows[i]["ReceivedQty"].ToString();
                    GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn1.Rows[i]["QTY"].ToString();
                }
            }
            else
            {
                DataTable DTPndGRn = new DataTable();

                //if (chkRetGrn.Checked == true)
                //{
                //    DTPndGRn = BL.GETSALESRETURNINSP("FillPendingGroupItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                //}
                //else if (chkRetGrn.Checked == false)
                {
                    DTPndGRn = BL.GETSALESRETURNINSP("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "","", "");
                }

                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                    GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["QTY"].ToString();
                }
            }
        }

        private void TxtsItemName_TextChanged(object sender, EventArgs e)
        {
            if (TxtGrpName.Text == "")
            {
                DataTable DTPndGRn = new DataTable();

                //if (chkRetGrn.Checked == true)
                //{
                //    DTPndGRn = BL.GETSALESRETURNINSP("FillPendingItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                //}
                //else if (chkRetGrn.Checked == false)
                {
                    DTPndGRn = BL.GETSALESRETURNINSP("FillPendingItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                }
                GrdPndGRN.Rows.Clear();
                TxtGrpName.Text = "";
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                    GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["QTY"].ToString();
                }
            }
            else
            {
                DataTable DTPndGRn = new DataTable();

                //if (chkRetGrn.Checked == true)
                //{
                //    DTPndGRn = BL.GETSALESRETURNINSP("FillPendingGroupItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                //}
                //if (chkRetGrn.Checked == false)
                {
                    DTPndGRn = BL.GETSALESRETURNINSP("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                }

                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                    GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["QTY"].ToString();
                }
            }
        }
        private void SFill()
        {
            try
            {
                
                    DataTable dt = new DataTable();
                    dt = BL.GETSALESRETURNINSP("TextChanged", TxtInsp1.Text, "", "", txtGrn1.Text, txtSupplier1.Text, txtItem1.Text, TxtFrom.Text, TxtTo.Text, txtLocation1.Text, MdlAuto.StrAccYear, "", "");
                    GrdRecp1.DataSource = dt;
                    //int rows = dt.Rows.Count;
                    //GrdRecp1.Rows.Clear();
                    //for (int i = 0; i < rows; i++)
                    //{
                    //    GrdRecp1.Rows.Add();
                    //    GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                    //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                    //    GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
                    //    GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                    //    GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                    //    GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                    //    GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                    //}
                }
           
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }
         private void Emp()
    {
        if (txtItem1.Text == "Press F1 For Help")
        {
            txtItem1.Text = "";
        }
        if (txtSupplier1.Text == "Press F1 For Help")
        {
            txtSupplier1.Text = "";
        }
        if (TxtInsp1.Text == "Press F1 For Help")
        {
            TxtInsp1.Text = "";
        }
        if (txtGrn1.Text == "Press F1 For Help")
        {
            txtGrn1.Text = "";
        }
        if (txtLocation1.Text == "Press F1 For Help")
        {
            txtLocation1.Text = "";
        }
    }

         private void Emp1()
         {
             if (txtItem1.Text == "")
             {
                 txtItem1.ForeColor = Color.Gray;
                 txtItem1.Text = "Press F1 For Help";
                 this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                 this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);

             }
             if (txtSupplier1.Text == "")
             {
                 txtSupplier1.ForeColor = Color.Gray;
                 txtSupplier1.Text = "Press F1 For Help";
                 this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                 this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);

             }
             if (TxtInsp1.Text == "")
             {
                 TxtInsp1.ForeColor = Color.Gray;
                 TxtInsp1.Text = "Press F1 For Help";
                 this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                 this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
             }

             if (txtGrn1.Text == "")
             {
                 txtGrn1.ForeColor = Color.Gray;
                 txtGrn1.Text = "Press F1 For Help";
                 this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                 this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
             }
             if (txtLocation1.Text == "")
             {
                 txtLocation1.ForeColor = Color.Gray;
                 txtLocation1.Text = "Press F1 For Help";
                 this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                 this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
             }
         }

         private void txtGrn1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Grn1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtGrn1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Grn1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                 txtGrn1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void txtGrn1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Grn1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtGrn1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtGrn1_Enter(object sender, EventArgs e)
         {
             if (txtGrn1.Text == "Press F1 For Help")
             {
                 txtGrn1.Text = "";
                 txtGrn1.ForeColor = Color.Black;
             }
         }

         private void txtGrn1_Leave(object sender, EventArgs e)
         {
             if (txtGrn1.Text.Length == 0)
             {
                 txtGrn1.Text = "Press F1 For Help";
                 txtGrn1.ForeColor = Color.LightGray;
             }
         }

         private void txtItem1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Item1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtItem1_Enter(object sender, EventArgs e)
         {
             if (txtItem1.Text == "Press F1 For Help")
             {
                 txtItem1.Text = "";
                 txtItem1.ForeColor = Color.Black;
             }
         }

         private void txtItem1_Leave(object sender, EventArgs e)
         {
             if (txtItem1.Text.Length == 0)
             {
                 txtItem1.Text = "Press F1 For Help";
                 txtItem1.ForeColor = Color.LightGray;
             }
         }

         private void txtItem1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Item1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                 txtItem1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void txtItem1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Item1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtItem1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtSupplier1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Supplier1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtSupplier1_Enter(object sender, EventArgs e)
         {
             if (txtSupplier1.Text == "Press F1 For Help")
             {
                 txtSupplier1.Text = "";
                 txtSupplier1.ForeColor = Color.Black;
             }
         }

         private void txtSupplier1_Leave(object sender, EventArgs e)
         {
             if (txtSupplier1.Text.Length == 0)
             {
                 txtSupplier1.Text = "Press F1 For Help";
                 txtSupplier1.ForeColor = Color.LightGray;
             }
         }

         private void txtSupplier1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Supplier1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                 txtSupplier1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void txtSupplier1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Supplier1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtSupplier1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void Dtp5_ValueChanged(object sender, EventArgs e)
         {
             try
             {
                 TxtFrom.Text = Convert.ToDateTime(Dtp5.Text).ToString("dd/MM/yyyy");
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void Dtp5_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtFrom.Text != "")
                 {
                     if (TxtTo.Text != "")
                     {
                         if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                         {
                             TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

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

         private void Dtp6_ValueChanged(object sender, EventArgs e)
         {
             try
             {
                 TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void Dtp6_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtTo.Text != "")
                 {
                     if (TxtFrom.Text != "")
                     {
                         if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                         {
                             TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                             if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                             {
                                 TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

         private void label28_Click(object sender, EventArgs e)
         {

         }

         private void txtLocation1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Location1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                 FrmV.Show(this);
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void txtLocation1_Enter(object sender, EventArgs e)
         {
             if (txtLocation1.Text == "Press F1 For Help")
             {
                 txtLocation1.Text = "";
                 txtLocation1.ForeColor = Color.Black;
             }
         }

         private void txtLocation1_Leave(object sender, EventArgs e)
         {
             if (txtLocation1.Text.Length == 0)
             {
                 txtLocation1.Text = "Press F1 For Help";
                 txtLocation1.ForeColor = Color.LightGray;
             }
         }

         private void txtLocation1_KeyPress(object sender, KeyPressEventArgs e)
         {
              try
             {

                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("Location1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                     e.Handled = true;
                 }
                  txtLocation1.Clear();
             }

             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         
         }

         private void txtLocation1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;

                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Location1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                     txtLocation1.Clear();
                 }
                 e.Handled = true;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void TxtScrub_TextChanged(object sender, EventArgs e)
         {
             digit();
             if (TxtScrub.Text != "")
             {
                 if (Convert.ToDouble(TxtScrub.Text) > 0)
                 {
                     BtnScrab.Enabled = true;
                     //TxtScrub.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text) - Convert.ToDouble(TxtReturnParty.Text)), 2).ToString();
                 }
                 else
                 {
                     BtnScrab.Enabled = false;
                 }
             }
         }

         private void TxtScrub_Validated(object sender, EventArgs e)
         {
             if (TxtScrub.Text != "")
             {
                 digit();
                 Double Scrup = 0;
                 if (TxtScrub.Text != "")
                 {
                     if (Convert.ToDouble(TxtRejQty.Text) >= (Convert.ToDouble(TxtReworkQty.Text) + Convert.ToDouble(TxtScrub.Text) + Convert.ToDouble(TxtReturnParty.Text)))
                     {
                         Scrup = Convert.ToDouble(TxtRejQty.Text) - (Convert.ToDouble(TxtReworkQty.Text));

                         if ((Convert.ToDouble(TxtRejQty.Text)) < Scrup)
                         {
                             MessageBox.Show("Scrub Qty Should not Greater Then Rejection Qty : Scrub Qty is - '" + Scrup + "'", SW.strCompanyName);
                             TxtScrub.Text = Math.Round(Scrup, 2).ToString();
                         }
                         else
                         {
                             TxtScrub.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - (Convert.ToDouble(TxtReworkQty.Text) + Convert.ToDouble(TxtReturnParty.Text))), 2).ToString();
                         }
                     }
                     else
                     {
                         MessageBox.Show("Scrub Qty Should not Greater Then Rejection Qty", SW.strCompanyName);
                         TxtScrub.Text = "0";
                     }
                 }
                 else
                 {
                     TxtScrub.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - (Convert.ToDouble(TxtReworkQty.Text) + Convert.ToDouble(TxtReturnParty.Text))), 2).ToString();
                 }
                // TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - (Convert.ToDouble(TxtReworkQty.Text) + Convert.ToDouble(TxtScrub.Text))), 2).ToString();
             }
         }

         private void TxtScrub_KeyPress(object sender, KeyPressEventArgs e)
         {
             //DataTable dta = new DataTable();
             //string slapllicable = "";
             //dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
             //if (dta.Rows.Count > 0)
             //{
             //    slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
             //}
             //if (slapllicable == "Yes")
             //{
             //    e.Handled = true;
             //}
             //else
             {
                 SW.SWNumeric(Convert.ToString(TxtScrub.Text), e);
             }
         }

         private void BtnScrab_Click(object sender, EventArgs e)
         {
             try
             {
                 if (TxtScrub.Text != "")
                 {
                     if (float.Parse(TxtScrub.Text.Trim()) > 0)
                     {
                         GrpScrap.Visible = true;
                         GrpScrap.BringToFront();
                         TxtScrapQty.Text = TxtScrub.Text;
                         TxtScrapSRNo.Text = TxtGrnNo.Text;
                         TxtScrapSRDt.Text = TxtGrnDate.Text;
                         TxtScrapInspNo.Text = TxtInspNo.Text;
                         TxtScrapInspDt.Text = TxtInspDate.Text;
                         GrdScrapreason.Rows.Clear();
                         GrdScrapreason.Rows[0].Cells[0].Selected = true;
                         GrdScrapreason.CurrentCell = GrdScrapreason.Rows[0].Cells[0];
                     }
                     if (DTScrapData.Rows.Count >= 1)
                     {
                         FillInnerScrapGrid(DTScrapData, "DTScrapData");
                     }
                 }
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void BtnScrapOk_Click(object sender, EventArgs e)
         {
             try
             {
                 InnerScrapDataDel(DTScrapData);
                 Double qty = Convert.ToDouble(TxtScrapQty.Text);
                 Double count = 0.0;
                 Double a = 0.0;
                 for (int i = 0; i < GrdScrapreason.Rows.Count - 1; i++)
                 {
                     count = Convert.ToDouble(GrdScrapreason.Rows[i].Cells[2].Value);
                     a = a + count;
                 }
                 for (int i = 0; i < GrdScrapreason.RowCount - 1; i++)
                 {
                     if (Convert.ToString(GrdScrapreason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdScrapreason.Rows[i].Cells[0].Value) == null)
                     {
                         MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                         GrdScrapreason.Rows[i].Cells[2].Value = 0.00;
                         GrdScrapreason.Rows.Clear();
                         goto Skip;
                     }
                     else
                     {
                         if (qty != a)
                         {
                             MessageBox.Show("Total Quantity mismatch with Scrap Quantity::" + qty, SW.strCompanyName);
                             return;
                         }
                     }
                 }

                 for (int i = 0; i < GrdScrapreason.RowCount - 1; i++)
                 {
                     String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                     DRowScrap = DTScrapData.NewRow();
                     DRowScrap["ScrapINSPNO"] = Convert.ToString(com);
                     DRowScrap["ScrapSLNO"] = Convert.ToInt32(i + 1);
                     DRowScrap["ScrapREASONCODE"] = Convert.ToString(GrdScrapreason.Rows[i].Cells[0].Value);
                     DRowScrap["ScrapQTY"] = Convert.ToString(GrdScrapreason.Rows[i].Cells[2].Value);
                     DTScrapData.Rows.Add(DRowScrap);
                     DTScrapAllocate = DTScrapData;
                 }
                 GrpScrap.Visible = false;
                 GrpScrap.SendToBack();
             Skip:
                 return;
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void BtnScrapCancel_Click(object sender, EventArgs e)
         {
             GrpScrap.Visible = false;
             GrpScrap.SendToBack();
             GrdScrapreason.Rows.Clear();
         }

         private void GrdScrapreason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
         {
             try
             {
                 if (GrdScrapreason.CurrentCell.ColumnIndex == 0)
                 {
                     Callsearch("ScrapREASON");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdScrapreason_CellEnter(object sender, DataGridViewCellEventArgs e)
         {
             try
             {
                 if (GrdScrapreason.CurrentCell.ColumnIndex == 0)
                 {
                     LblSCF1.Visible = true;
                 }
                 if (GrdScrapreason.RowCount > 1)
                 {
                     LblSF2.Visible = true;
                 }
                 else
                 {
                     LblSF2.Visible = false;
                 }
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void GrdScrapreason_CellLeave(object sender, DataGridViewCellEventArgs e)
         {
             try
             {
                 if (GrdScrapreason.CurrentCell.ColumnIndex == 0)
                 {
                     LblSCF1.Visible = false;
                 }
                 if (GrdScrapreason.RowCount > 1)
                 {
                     LblSF2.Visible = true;
                 }
                 else
                 {
                     LblSF2.Visible = false;
                 }
             }
             catch (Exception Ex)
             {
                 MessageBox.Show(Ex.Message.ToString());
             }
         }

         private void GrdScrapreason_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 int keyCode = (int)Keys.F1;
                 if (e.KeyCode == Keys.Enter)
                 {
                     e.SuppressKeyPress = true;
                     SW.SWGridLastColRowGen(GrdScrapreason, 0, 13);
                 }
                 if ((int)e.KeyCode == keyCode)
                 {
                     if (GrdScrapreason.CurrentCell.ColumnIndex == 0)
                     {
                         Callsearch("ScrapREASON");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                         FrmV.Show(this);
                     }
                     else
                     {
                         e.SuppressKeyPress = false;
                     }
                 }
                 if (e.KeyCode == Keys.F2)
                 {
                     String REASONCODE;
                     REASONCODE = Convert.ToString(GrdScrapreason.CurrentRow.Cells[0].Value);
                     SW.STRowDelete(GrdScrapreason);
                     InnerScrapDataDelF2(DTCondAcptData, REASONCODE);
                 }
                 if (e.KeyCode == Keys.F3)
                 {
                     DataGridViewRow DataGrid = new DataGridViewRow();
                     GrdScrapreason.Rows.Insert(GrdScrapreason.CurrentRow.Index, DataGrid);
                 }
                 SW.SWRowHeaderNo(GrdScrapreason);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdScrapreason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
         {
             SW.SWRowHeaderNo(GrdScrapreason);
         }

         private void TxtSuppCode_TextChanged(object sender, EventArgs e)
         {

         }

         private void BtnSerialNo_Click(object sender, EventArgs e)
         {
             if (TxtAccQty.Text != "")
             {
                 if (TxtItemCode.Text != "" && Convert.ToDouble(TxtAccQty.Text) > 0)
                 {
                      string ItemType = SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text, "", "", "", "");
                       if (ItemType == "Yes")
                       {
                           PnlSerialNo.Visible = true;
                           PnlSerialNo.BringToFront();
                           TxtNewSLItemCode.Text = TxtItemCode.Text;
                           TxtNewSLItemName.Text = TxtItemName.Text;
                           TxtNewSLQty.Text = TxtAccQty.Text;
                       }
                 }
             }
         }

         private void BtnMissing_Click(object sender, EventArgs e)
         {
             if (TxtInspQty.Text != "")
             {
                 if (TxtItemCode.Text != "" && Convert.ToDouble(TxtInspQty.Text) > 0)
                 {
                     GrpMissing.Visible = true;
                     GrpMissing.BringToFront();
                     TxtMissingItemCode.Text = TxtItemCode.Text;
                     TxtMissingItemName.Text = TxtItemName.Text;
                     TxtMissqty.Text=TxtInspQty.Text;
                 }
             }
         }

         private void BtnMissingOk_Click(object sender, EventArgs e)
         {
            GrpMissing.SendToBack();
         }

         private void FlxMissing_MouseDoubleClick(object sender, MouseEventArgs e)
         {
             if (FlxMissing.MouseRow > 0 && FlxMissing.MouseCol > 0)
             {
                 if (FlxMissing.ColSel == 1)
                 {
                     Callsearch("MissingItem");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.ShowDialog(this);
                 }
             }
         }

         private void FlxMissing_KeyPress(object sender, KeyPressEventArgs e)
         {
             int selectedRows = FlxMissing.Row;
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                if (FlxMissing.ColSel == 1)
                {
                    Callsearch("MissingItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                    FrmV.ShowDialog(this);
                }
            }
         }

         private void FlxMissing_KeyDown(object sender, KeyEventArgs e)
         {
             int keyCode = (int)Keys.F1;
             if (e.KeyCode == Keys.Enter)
             {
                 e.SuppressKeyPress = true;
                 SW.SWFlexLastColRowGen(FlxMissing, FlxMissing.Cols.Count, 13);
             }
             if ((int)e.KeyCode == keyCode)
             {
                 if (FlxMissing.ColSel == 1)
                 {
                     Callsearch("MissingItem");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.ShowDialog(this);
                 }
             }
         }

         private void FlxMissing_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
         {
             double Total = 0.00;
             if (Convert.ToString(FlxMissing[FlxMissing.RowSel, 3]) == "")
             {
                 FlxMissing[FlxMissing.RowSel, 3] = "0.00";
             }
             if (FlxMissing.ColSel == 3)
             {
                 if (Convert.ToString(FlxMissing[FlxMissing.RowSel, 1]) != "")
                 {
                     Total =Convert.ToDouble(TxtInspQty.Text) * Convert.ToDouble(FlxMissing[FlxMissing.RowSel, 4]);
                     if (Convert.ToDouble(FlxMissing[FlxMissing.RowSel, 3]) > Total)
                     {
                         FlxMissing[FlxMissing.RowSel, 3] = "0.00";
                         MessageBox.Show("Shortage Qty should not be greater than inspection Qty");
                     }
                 }
             }
         }

         private void GrdNewSLNo_CellEnter(object sender, DataGridViewCellEventArgs e)
         {
             if (GrdNewSLNo.CurrentCell.ColumnIndex > 1)
             {
                 TotalSerialNo();
             }
         }

         private void GrdNewSLNo_CellLeave(object sender, DataGridViewCellEventArgs e)
         {
             if (GrdNewSLNo.CurrentCell.ColumnIndex > 1)
             {
                 TotalSerialNo();
             }
         }

         private void GrdNewSLNo_KeyDown(object sender, KeyEventArgs e)
         {
             if (e.KeyCode == Keys.Enter)
             {
                 e.SuppressKeyPress = true;
                 SW.SWGridLastColRowGen(GrdNewSLNo, 0, 13);
             }
             if (e.KeyCode == Keys.F1)
             {
                 if (GrdNewSLNo.CurrentCell.ColumnIndex == 0)
                 {
                     Callsearch("BatchLocation");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalesRetInsp");
                     FrmV.Show(this);
                 }
             }
             if (GrdNewSLNo.CurrentCell.ColumnIndex > 1)
             {
                 TotalSerialNo();
             }
             if (e.KeyCode == Keys.F2)
             {
                 SW.STRowDelete(GrdNewSLNo);
             }
             if (e.KeyCode == Keys.F3)
             {
                 DataGridViewRow DataGrid = new DataGridViewRow();
                 GrdNewSLNo.Rows.Insert(GrdNewSLNo.CurrentRow.Index, DataGrid);
             }
             SW.SWRowHeaderNo(GrdNewSLNo);
         }

         private void GrdNewSLNo_KeyPress(object sender, KeyPressEventArgs e)
         {

         }

         private void TotalSerialNo()
         {
             try
             {
               double RangeCount = 0;
                 double StartNo = 0, EndNo = 0, TotalCount = 0;
                 string PreFix = "";
                 for (int i = 0; i < GrdNewSLNo.Rows.Count - 1; i++)
                 {
                     PreFix = Convert.ToString(GrdNewSLNo.Rows[i].Cells[1].Value);
                     if (Convert.ToString(GrdNewSLNo.Rows[i].Cells[1].Value) != "")
                     {
                         if (Convert.ToInt16(PreFix.Length) != 6)
                         {
                             MessageBox.Show("Batch Prefix Should Be Must 6 Digit", SW.strCompanyName);
                             GrdNewSLNo.Rows[i].Cells[1].Value = "";
                             return;
                         }
                     }
                     StartNo = Convert.ToDouble(GrdNewSLNo.Rows[i].Cells[2].Value);
                     EndNo = Convert.ToDouble(GrdNewSLNo.Rows[i].Cells[3].Value);
                     RangeCount = (Convert.ToDouble(EndNo) - Convert.ToDouble(StartNo)) + 1;
                     TotalCount = TotalCount + RangeCount;
                 }
                 TxtSerialNoTotal.Text = TotalCount.ToString();
                 if (GrdNewSLNo.Text == "")
                 {
                     GrdNewSLNo.Text = "0.0";
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }

         }

         private void BtnSlNewOk_Click(object sender, EventArgs e)
         {
             if (SW.SWGridValidate(GrdNewSLNo))
             {
                 if (TxtItemCode.Text != "")
                 {
                     string Location = "", Batch = "";
                     double StartNo = 0.0, EndNo = 0.0;
                     TotalSerialNo();
                     if (TxtSerialNoTotal.Text == "")
                     {
                         TxtSerialNoTotal.Text = "0.0";
                     }
                     if (Math.Round(Convert.ToDouble(TxtNewSLQty.Text), 0) == Math.Round(Convert.ToDouble(TxtSerialNoTotal.Text), 0))
                     {
                         GrdGrnSerial.Rows.Clear();
                         for (int i = 0; i < GrdNewSLNo.RowCount - 1; i++)
                         {
                             Location = Convert.ToString(GrdNewSLNo.Rows[i].Cells[0].Value);
                             Batch = Convert.ToString(GrdNewSLNo.Rows[i].Cells[1].Value);
                             StartNo = Convert.ToDouble(GrdNewSLNo.Rows[i].Cells[2].Value);
                             EndNo = Convert.ToDouble(GrdNewSLNo.Rows[i].Cells[3].Value);

                             DataSet DS = new DataSet();
                             int SlCount = 0;
                             string GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                             DS = BL.InvoiceDatas("ChkSlNoInSalReturn", TxtLocationCode.Text, "", TxtNewSLItemCode.Text, Batch, StartNo, EndNo, GroupCode, "", Location);
                             int row = DS.Tables[0].Rows.Count;
                             if (row > 0)
                             {
                                 if (DS.Tables[0].Rows[0]["SlCount"] != DBNull.Value)
                                 {
                                     SlCount = Convert.ToInt16(DS.Tables[0].Rows[0]["SlCount"]);
                                 }
                             }
                             if (SlCount > 0)
                             {
                                 MessageBox.Show("Already Inwarded This Row No --> " + Convert.ToInt16(i + 1) + " ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                 return;

                             }
                             GenerateSerialNo(Location, Batch, StartNo, EndNo);
                         }

                        if (ChkSlNoInnerQty() == false)
                        {
                        return;
                        }

                         PnlSerialNo.Visible = false;
                     }
                     else
                     {
                         MessageBox.Show("Received Qty and SerialNo Qty Mismatchhed", SW.strCompanyName, MessageBoxButtons.OKCancel, MessageBoxIcon.Warning);
                         return;
                     }
                 }
                 else
                 {
                     MessageBox.Show("Item Code Should Not Be Empty", SW.strCompanyName, MessageBoxButtons.OKCancel, MessageBoxIcon.Error);
                     return;
                 }

                

             }

         }
         

         private void BtnSlNewCancel_Click(object sender, EventArgs e)
         {
             PnlSerialNo.SendToBack();
         }

         private void GenerateSerialNo(String Location, String BatchNo, double StartingNo, double EndingNo)
         {
             try
             {

                 double RangeCount = 0;
                 int RowCount = 0;
                 RangeCount = (Convert.ToDouble(EndingNo) - Convert.ToDouble(StartingNo)) + 1;
                 RowCount = GrdGrnSerial.RowCount;

                 if (RowCount == 0)
                 {
                     GrdGrnSerial.Rows.Clear();
                 }
                 int i = 0;
                 if (RangeCount > 0)
                 {
                     while (i < RangeCount)
                     {
                         RowCount = GrdGrnSerial.RowCount;
                         GrdGrnSerial.Rows.Add();
                         GrdGrnSerial.Rows[RowCount - 1].Cells[0].Value = Convert.ToString(Location);
                         GrdGrnSerial.Rows[RowCount - 1].Cells[1].Value = Convert.ToString(BatchNo);
                         GrdGrnSerial.Rows[RowCount - 1].Cells[2].Value = "1";
                         GrdGrnSerial.Rows[RowCount - 1].Cells[3].Value = Convert.ToString(Location) + "-" + BatchNo + "-" + (Convert.ToDouble(StartingNo) + Convert.ToDouble(i));
                         GrdGrnSerial.Rows[RowCount - 1].Cells[4].Value = (Convert.ToDouble(StartingNo) + Convert.ToInt16(i));
                         RowCount++;
                         i++;
                     }
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private bool ChkSlNoInnerQty()
         {

             bool ChkQty = true;
             DataTable DTMain = new DataTable();
             DataRow DRow1;

             try
             {
                 DTMain.Columns.Add(new DataColumn("SlNo", typeof(string)));
                for (int i = 0; i < GrdGrnSerial.RowCount - 1; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["SlNo"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[3].Value);
                    DTMain.Rows.Add(DRow1);
                }


                var duplicates = DTMain.AsEnumerable().GroupBy(r => r[0]).Where(gr => gr.Count() > 1).ToList();
                duplicates = DTMain.AsEnumerable().GroupBy(r => r[0]).Where(gr => gr.Count() > 1).ToList();
                if (duplicates.Any())
                {
                    /// MessageBox.Show("Duplicate found for Classes: {0}", String.Join(", ", duplicates.Select(dupl => dupl.Key)));
                    MessageBox.Show("Check The Duplicate Serial No",SW.strCompanyName); 
                    ChkQty = false;
                }
                DTMain.Rows.Clear();
             }
             catch (Exception ex)
             {
                 MessageBox.Show("" + ex + "");
             }
             return ChkQty;
         }

         private void GrdSaleRetInsp_DataError(object sender, DataGridViewDataErrorEventArgs e)
         {
             SW.CopyAndPasteErrorHandle("", GrdSaleRetInsp, e);
         }

         private void GrdRecp1_Sorted(object sender, EventArgs e)
         {
             SW.SWRowHeaderNo(GrdRecp1);
         }

         private void btnGet_Click(object sender, EventArgs e)
         {
             try
             {
                 if (TxtSearch.Text != "")
                 {
                     AddPndGRNList();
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

         private void BtnPrevious_Click(object sender, EventArgs e)
         {

             this.CurrentPageIndex = 1;
             TxtPageNo.Text = CurrentPageIndex.ToString();
             FillGrid();
         }

         private void BtnFirst_Click(object sender, EventArgs e)
         {
             if (this.CurrentPageIndex > 1)
             {
                 this.CurrentPageIndex--;
                 TxtPageNo.Text = CurrentPageIndex.ToString();
                 FillGrid();
             }
         }

         private void BtnNext_Click(object sender, EventArgs e)
         {
             if (this.CurrentPageIndex < this.TotalPage)
             {
                 this.CurrentPageIndex++;
                 TxtPageNo.Text = CurrentPageIndex.ToString();
                 FillGrid();
             }
         }

         private void BtnLast_Click(object sender, EventArgs e)
         {
             this.CurrentPageIndex = TotalPage;
             TxtPageNo.Text = CurrentPageIndex.ToString();
             FillGrid();
         }

         private void TxtPageNo_TextChanged(object sender, EventArgs e)
         {
             if (GrdRecp1.Rows.Count > 1)
             {
                 if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                 {
                     SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                     if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                     {
                         MessageBox.Show(" Maximum pages are " + TotalPage + "");

                         if (this.TotalPage > 0)
                         {
                             this.CurrentPageIndex = 1;
                             TxtPageNo.Text = CurrentPageIndex.ToString();
                         }
                     }
                 }
                 else
                 {
                     TxtPageNo.Clear();
                     TxtPageNo.Focus();
                 }
             }
         }

         private void TxtPageNo_Validated(object sender, EventArgs e)
         {

             if (Convert.ToDouble(GrdRecp1.Rows.Count) > 2)
             {
                 if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                 {
                     SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                 }
             }
         }

         private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW.PageNoNumeric(TxtPageNo, e);
         }

         private void BtnGo_Click(object sender, EventArgs e)
         {
             if (GrdRecp1.Rows.Count > 1)
             {
                 if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                 {
                     if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                     {
                         CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                         FillGrid();
                     }
                 }
                 else
                 {
                     MessageBox.Show("Page Number Should Not be Empty");
                 }
             }

         }

         private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
         {
             CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
             this.CurrentPageIndex = 1;
             Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             if (this.TotalPage > 0)
             {
                 TxtPageNo.Text = "1";
             }

             FillGrid();
             TxtPageNo_Validated("", e);
             BtnShowAll.Focus();
         }

         private void CalculateTotalPages(int PageSize)
         {
             DataTable dt = new DataTable();
             dt = BL.GETSALESRETURNINSP("Fill1", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
             int rowCount = dt.Rows.Count;
             this.TotalPage = rowCount / PageSize;
             if (rowCount % PageSize > 0) // if remainder is more than  zero 
             {
                 this.TotalPage += 1;
             }
         }

         private void GrbReason_Enter(object sender, EventArgs e)
         {

         }
    }
}