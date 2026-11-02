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
    public partial class FrmRnDRecInsp : Form
    {
        SWOTCommon SW = new SWOTCommon();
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

        DataRow DRowRework;
        DataRow DRowAcpt;
        DataRow DRowCondAcpt;
        DataTable DTReworkData = new DataTable();
        DataTable DTAcptData = new DataTable();
        DataTable DTCondAcptData = new DataTable();
        DataTable DTReworkAllocate = new DataTable();
        DataTable DTAcptAllocate = new DataTable();
        DataTable DTCondAcptAllocate = new DataTable();
        DataTable dtSl = new DataTable();

        public FrmRnDRecInsp()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmRnDRecInsp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                SW.SWGridColor(GrdPndGRN);
                SW.SWGridColor(GrdRecInsp);
                SW.SWGridColor(GrdRejReason);
                SW.SWGridColor(GrdRecp1);
                SW.SWGridColor(GrdAcceptReason);
                SW.SWGridColor(GrdCondReason);
                SW.SWGridColor(GrdReworkReason);
                SW.SWRowHeaderNo(GrdRecInsp);
                SW.SWRowHeaderNo(GrdRejReason);
                SW.SWRowHeaderNo(GrdRecp1);
                SW.SWRowHeaderNo(GrdPndGRN);
                SW.SWRowHeaderNo(GrdAcceptReason);
                SW.SWRowHeaderNo(GrdCondReason);
                SW.SWRowHeaderNo(GrdReworkReason);
                SW.SetFunctionalrights("R & D", "Supplier Inspection");
                SW.SWFormButtonStatus(this, "");
                SW.SWRowHeaderNo(GrdGrnSlMain);
                SW.SWGridColor(GrdGrnSlMain);
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                TxtInspBy.Text = MdlAuto.StrUserName;
                digit();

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
                DtData1.Columns.Add(new DataColumn("SLNO", typeof(int)));

                DTAcptData.Columns.Add(new DataColumn("AcptINSPNO", typeof(String)));
                DTAcptData.Columns.Add(new DataColumn("AcptREASONCODE", typeof(String)));
                DTAcptData.Columns.Add(new DataColumn("AcptQTY", typeof(String)));
                DTAcptData.Columns.Add(new DataColumn("AcptSLNO", typeof(int)));

                DTCondAcptData.Columns.Add(new DataColumn("CondAcptINSPNO", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptREASONCODE", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptQTY", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptSLNO", typeof(int)));

                DTReworkData.Columns.Add(new DataColumn("ReworkINSPNO", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkREASONCODE", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkQTY", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkSLNO", typeof(int)));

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
                dtSl.Columns.Add(new DataColumn("TotalCondiAcptQty", typeof(String)));
                dtSl.Columns.Add(new DataColumn("TotalReworkQty", typeof(String)));
                dtSl.Columns.Add(new DataColumn("SLNO", typeof(int)));
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmRnDRecInsp_KeyPress(object sender, KeyPressEventArgs e)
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
                        _intIncNo = SW.SWGetMaxCode1("TBL_RnDSUPPINSPHD", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtInspDate.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
                        _intIncNo = SW.SWGetMaxCode1("TBL_RnDSUPPINSPHD", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));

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
                String com = TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text;
                DataRow DRow = null;
                DtAllocate.Rows.Clear();
                for (int i = 0; i < GrdRecInsp.RowCount - 1; i++)
                {
                    DRow = Dt2.NewRow();
                    DRow["InspNo"] = Convert.ToString(com);
                    DRow["Charact"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[0].Value);
                    DRow["Parameter"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[1].Value);
                    DRow["TolMin"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[2].Value);
                    DRow["TOLMax"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[3].Value);
                    DRow["Method"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[4].Value);
                    DRow["M1"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[5].Value);
                    DRow["M2"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[6].Value);
                    DRow["M3"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[7].Value);
                    DRow["M4"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[8].Value);
                    DRow["M5"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[9].Value);
                    DRow["M6"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[10].Value);
                    DRow["M7"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[11].Value);
                    DRow["M8"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[12].Value);
                    DRow["M9"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[13].Value);
                    DRow["M10"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[14].Value);
                    DRow["Deviation"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[15].Value);
                    DRow["NCRNo"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[16].Value);
                    DRow["Remarks"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[17].Value);
                    DRow["slno"] = Convert.ToInt32(i + 1);
                    Dt2.Rows.Add(DRow);
                    DtAllocate = Dt2;
                }
                DtAllocate1 = DtData1;
                DtAllocateSl = dtSl;
                DTCondAcptAllocate = DTCondAcptData;
                DTReworkAllocate = DTReworkData;

                DtInsert = BL.RnDGETSUPINSPHD(Flagtype, com.ToString(), TxtInspDate.Text, TxtAccYear.Text,
                TxtInspNo.Text, TxtSuppCode.Text, TxtGrnNo.Text, TxtGrnDate.Text,
                TxtGroupCode.Text, TxtItemCode.Text, TxtUom.Text,
                TxtGRNQty.Text, TxtInspQty.Text, TxtRejQty.Text, TxtInspBy.Text, TxtAppBy.Text, TxtCertNo.Text,
                TxtCertDate.Text, TxtBillNo.Text, TxtBillDate.Text, TxtRemarks.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                DtAllocate, DtAllocate1, DtAllocateSl, TxtLocationCode.Text, TxtAccQty.Text, TxtCondAcptQty.Text,
                TxtReturnParty.Text, TxtReworkQty.Text, TxtPendingGrn.Text, DTCondAcptAllocate, DTReworkAllocate);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Inspection No" + " " + Convert.ToString(TxtInspNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SetFunctionalrights("R & D", "Supplier Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtInspNo.ReadOnly = true;
                    Dt2.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    GrdRecInsp.Rows.Clear();
                    GrdGrnSlMain.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    TxtAccQty.ReadOnly = false;
                    TxtCondAcptQty.ReadOnly = false;
                    digit();
                    FillGrid(); SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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
                    case "REASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON", "REASON", "ReasonCode", "ReasonName", this, "", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ReworkREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON", "ReworkREASON", "ReasonCode", "ReasonName", this, "", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CondAcptREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON", "CondAcptREASON", "ReasonCode", "ReasonName", this, "", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SUPPLIER":
                        SW.SWComSearch("select Distinct SupplierCode,SupplierName from VIWRnDSUPPGRNPND where LocationCode='" + TxtLocationCode.Text + "'  ", "SUPPLIER", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "INSPBY":
                        SW.SWComSearch("select Distinct EmployeeCode,EmployeeName from TBL_EmployeeMaster", "INSPBY", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "APPBY":
                        SW.SWComSearch("select Distinct EmployeeCode,EmployeeName  from TBL_EmployeeMaster", "APPBY", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ITEM":
                        SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from VIWRnDSUPPGRNPND a,Tbl_RnDSupGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "'", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                        break;

                    case "INSPNO":
                        SW.SWComSearch("select distinct InspNo,InspDt,SuppCode as PartyCode,c.PartyName,GRNNo,a.ItemCode,b.ItemName from TBL_RnDSUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "INSPNO", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.PartyName", "Party Name", "GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "REASON":
                        int RowCount;
                        if (SW.SWGridCheckReaptedTwo(GrdRejReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdRejReason.Rows.Add();
                            RowCount = GrdRejReason.RowCount;
                            GrdRejReason.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdRejReason.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdRejReason.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRejReason.CurrentCell = GrdRejReason.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "ReworkREASON":
                        int RowCount1;
                        if (SW.SWGridCheckReaptedTwo(GrdReworkReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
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
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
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
                        TxtSuppCode.Focus();
                        break;

                    case "APPBY":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        TxtCertNo.Focus();
                        break;

                    case "INSPNO":
                        TxtInsp1.Text = Convert.ToString(FrmView.listvar);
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
                        GrdRecInsp.Rows.Clear();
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
                        TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItem", "ItemCode", FrmView.ListSubVar2, "", "", "", "");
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
                        GrdRecInsp.Rows.Clear();
                        DisplayMaterial(FrmView.ListSubVar1, FrmView.ListSubVar2);

                        digit();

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
                dtmatdisp = BL.RnDGETSUPPINSPDelete("DisplayMaterial", MaterialName);
                GrdRecInsp.Rows.Clear();

                if (dtmatdisp.Rows.Count > 0)
                {
                    for (int i = 0; i < dtmatdisp.Rows.Count; i++)
                    {
                        GrdRecInsp.Rows.Add();
                        GrdRecInsp.Rows[i].Cells[0].Value = dtmatdisp.Rows[i]["Characterstics"].ToString();
                        GrdRecInsp.Rows[i].Cells[1].Value = dtmatdisp.Rows[i]["Specification"].ToString();
                        GrdRecInsp.Rows[i].Cells[2].Value = dtmatdisp.Rows[i]["Tolmin"].ToString() + dtmatdisp.Rows[i]["Tolerancemin"].ToString();
                        GrdRecInsp.Rows[i].Cells[3].Value = dtmatdisp.Rows[i]["Tolmax"].ToString() + dtmatdisp.Rows[i]["ToleranceMax"].ToString();
                        GrdRecInsp.Rows[i].Cells[4].Value = dtmatdisp.Rows[i]["MethodCheck"].ToString();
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
                ds = BL.RnDGETSUPPINSPDelete(Type, INSPNO);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    TxtSuppCode.Text = ds.Rows[0]["SuppCode"].ToString();
                    TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", TxtSuppCode.Text);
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
                    TxtReturnParty.Text = ds.Rows[0]["ReturnPartyQty"].ToString();
                    TxtReworkQty.Text = ds.Rows[0]["ReworkQty"].ToString();
                    TxtPendingGrn.Text = ds.Rows[0]["GRNPending"].ToString();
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
                ds = BL.RnDGETSUPPINSPDelete(Type, INSPNO);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    GrdRecInsp.Rows.Clear();
                    for (int i = 0; i < ds.Rows.Count; i++)
                    {
                        GrdRecInsp.Rows.Add();
                        GrdRecInsp.Rows[i].Cells[0].Value = ds.Rows[i]["Charact"].ToString();
                        GrdRecInsp.Rows[i].Cells[1].Value = ds.Rows[i]["Parameter"].ToString();
                        GrdRecInsp.Rows[i].Cells[2].Value = ds.Rows[i]["TOLMIN"].ToString();
                        GrdRecInsp.Rows[i].Cells[3].Value = ds.Rows[i]["TOLMAX"].ToString();
                        GrdRecInsp.Rows[i].Cells[4].Value = ds.Rows[i]["METHOD"].ToString();
                        GrdRecInsp.Rows[i].Cells[5].Value = ds.Rows[i]["M1"].ToString();
                        GrdRecInsp.Rows[i].Cells[6].Value = ds.Rows[i]["M2"].ToString();
                        GrdRecInsp.Rows[i].Cells[7].Value = ds.Rows[i]["M3"].ToString();
                        GrdRecInsp.Rows[i].Cells[8].Value = ds.Rows[i]["M4"].ToString();
                        GrdRecInsp.Rows[i].Cells[9].Value = ds.Rows[i]["M5"].ToString();
                        GrdRecInsp.Rows[i].Cells[15].Value = ds.Rows[i]["Deviation"].ToString();
                        GrdRecInsp.Rows[i].Cells[16].Value = ds.Rows[i]["NCRNO"].ToString();
                        GrdRecInsp.Rows[i].Cells[17].Value = ds.Rows[i]["Remarks"].ToString();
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
                DtData1 = BL.RnDGETSUPPINSPDelete(Type, InspNo);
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
                DTCondAcptData = BL.RnDGETSUPPINSPDelete(Type, InspNo);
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
                DTReworkData = BL.RnDGETSUPPINSPDelete(Type, InspNo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerSl(String Type, String InspNo)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    dtSl.Rows.Clear();
                    dtSl = BL.RnDGETSUPPINSPDelete("SelectInnerSl", Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value));
                    // dtSl = BL.GETSUPPINSPDelete(Type, InspNo);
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
                if (StrAction == "Submit" || StrAction == "UPDATE" || StrAction == "Edit" || StrAction == "DELETE")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, TxtInspDate);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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

                    double OldQty = Convert.ToDouble(SW.SWGetTblFld("InspectionQty", "TBL_RnDSUPPINSPHD", "InspNo", TxtLocationCode.Text + TxtInspNo.Text+"/"+TxtAccYear.Text, "", "", "", ""));
                    
                    string PendingGRN = SW.SWGet_NameTwo("QTY", "VIWRnDSUPPGRNPND", "GrnNo", TxtGrnNo.Text, "ItemCode", TxtItemCode.Text);
                    if (string.IsNullOrEmpty(PendingGRN))
                    { 
                        PendingGRN="0.0";
                    }
                    
                    if ((Convert.ToDouble(PendingGRN)+Convert.ToDouble(OldQty)) < Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Inspection Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtPendingGrn.Text = PendingGRN;
                        TxtInspQty.Focus();
                        return;
                    }
                    else
                    {
                        Double PndIssue;
                        PndIssue = Convert.ToDouble(PendingGRN) - Convert.ToDouble(TxtInspQty.Text);
                        TxtPendingGrn.Text = PndIssue.ToString();

                        DataTable dta = new DataTable();
                        string slapllicable = "";
                        dta = BL.RnDSelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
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
                            TxtAccQty.ReadOnly = true;
                            TxtCondAcptQty.ReadOnly = true;

                            TxtSlItemCode.Text = TxtItemCode.Text;
                            TxtSlItemName.Text = TxtItemName.Text;
                            TxtSlQty.Text = TxtInspQty.Text;
                            if (BtnSubmit.Text == "&Submit")
                            {
                                DataTable dt = new DataTable();
                                dt = BL.RnDSelectSuppInsp("Insp", TxtGrnNo.Text, TxtItemCode.Text);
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
                        //GrdRecInsp.Visible = false;
                        //SW.SWTxtBoxVisibleFalse(this);
                        //SW.SWLabelVisibleFalse(this);
                        //BtnRejReason.Visible = false;
                        //BtnOk.Visible = true;
                        //LblDelRow.Visible = false;
                        //button1.Visible = true;
                        //GrdRejReason.Visible = true;
                        //GrdRecInsp.Visible = false;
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
            try
            {
                Callsearch("INSPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS10, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("INSPBY");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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

        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("INSPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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

        private void GrdRecInsp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRecInsp, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdRecInsp);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRecInsp.Rows.Insert(GrdRecInsp.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRecInsp);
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
                                GrdReworkReason.Rows[intr].Cells[0].Value = DataReworkTab.Rows[inti]["ReworkREASONCODE"].ToString();
                                GrdReworkReason.Rows[intr].Cells[1].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "ReasonCode", Convert.ToString(GrdReworkReason.Rows[intr].Cells[0].Value));
                                GrdReworkReason.Rows[intr].Cells[2].Value = DataReworkTab.Rows[inti]["ReworkQTY"].ToString();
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
                dta = BL.RnDSelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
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
                        dt = BL.RnDSelectSuppInsp("Insp", TxtGrnNo.Text, TxtItemCode.Text);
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
                        Tmpvar = SW.SWGetTblFld("CertNo", "TBL_RnDSUPPINSPHD", "SuppCode", TxtSuppCode.Text, "Accyear", TxtAccYear.Text, "CertNo", TxtCertNo.Text);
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

        private void GrdRecInsp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRecInsp.RowCount > 1)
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

        private void GrdRecInsp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRecInsp.RowCount > 1)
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

        private void GrdRecInsp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRecInsp);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmRnDRecInsp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Supplier Inspection");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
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
                for (int i = 0; i < GrdRecInsp.RowCount - 1; i++)
                {
                    bool No;
                    for (int j = 5; j < 14; j++)
                    {
                        No = IsDouble(Convert.ToString(GrdRecInsp.Rows[i].Cells[j].Value));
                        TolMin = Convert.ToDouble(GrdRecInsp.Rows[i].Cells[2].Value);
                        TolMax = Convert.ToDouble(GrdRecInsp.Rows[i].Cells[3].Value);
                        Min = TolMin;
                        Max = TolMax;
                        if (No == true)
                        {
                            if (Min > Convert.ToDouble(GrdRecInsp.Rows[i].Cells[j].Value))
                            {
                                GrdRecInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else if (Max < Convert.ToDouble(GrdRecInsp.Rows[i].Cells[j].Value))
                            {
                                GrdRecInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else
                            {
                                GrdRecInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                                GrdRecInsp.Rows[i].Cells[j].Style.BackColor = Color.White;
                            }
                        }
                        else
                        {
                            GrdRecInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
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
                    if (SW.EntryDtChk("Test Certification Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtCertDate.Text), "InspDt") == false)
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
                    if (SW.ChkRepeatData("TBL_RnDSUPPINSPHD", "InspNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (ChkInnerReasonQty() == false)
                {
                    return;
                }

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdRecInsp))
                    {
                        Double InspTotal = 0;
                        InspTotal = Convert.ToDouble(TxtAccQty.Text) + Convert.ToDouble(TxtCondAcptQty.Text) + Convert.ToDouble(TxtRejQty.Text);
                        if (Convert.ToDouble(TxtInspQty.Text) == InspTotal)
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
                GrdRecp1.Rows.Clear();
                DataTable dt = new DataTable();
                dt = BL.RnDGETSUPPINSPDelete("Fill", SWOT_MFG.MdlAuto.StrAccYear);
                int rows = dt.Rows.Count;
                GrdRecp1.Rows.Clear();
                for (int i = 0; i < rows; i++)
                {
                    GrdRecp1.Rows.Add();
                    GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                    GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
                    GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                    GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                    GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                    GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                }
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
                if (Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdRecp1.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("R & D", "Supplier Inspection");
                        //FrmRnDRecInsp_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        TxtInspNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        TxtAccYear.Text = no[1];
                        TxtInspDate.Text = SW.SWGet_Name("InspDt", "TBL_RnDSUPPINSPHD", "InspNo", sp);
                        DisplayHeaderTable("SelectHd", sp);
                        DisplayDtTable("SelectDt", sp);
                        DisplayInner("SelectInner", sp);
                        DisplayInnerSl("SelectInnerSl", sp);
                        DisplayCondAcptInner("SelectCondAsptInner", sp);
                        DisplayReworkInner("SelectReworkInner", sp);
                        digit();
                        tbRecp.SelectedTab = Add;
                        TxtLocationCode.Focus();
                    }
                    else if (GrdRecp1.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("R & D", "Supplier Inspection");
                        //FrmRnDRecInsp_Activated("", e);
                        StrAction = "Delete";
                        TxtInspNo.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value);
                        if (MdlAuto.StrDelete == "1")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value);
                            DisplayHeaderTable("SelectHd", sp);
                            DisplayDtTable("SelectDt", sp);
                            DisplayInner("SelectInner", sp);
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.RnDGETSUPPINSPDelete("Delete", Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value));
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
                            GrdRecInsp.Rows.Clear();
                            TxtInsp1.Clear();
                            SW.SWCntrlsClear(this);
                            TxtInspBy.Text = MdlAuto.StrUserName;
                            FillGrid();
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            CodeGen();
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
                    GrdRecInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    TxtInspBy.Text = MdlAuto.StrUserName;
                    TxtAccQty.ReadOnly = false;
                    TxtCondAcptQty.ReadOnly = false;
                    FillGrid();
                    SW.SetFunctionalrights("R & D", "Supplier Inspection");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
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
                        GrdRecInsp.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        TxtAccQty.ReadOnly = false;
                        TxtCondAcptQty.ReadOnly = false;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtInspBy.Text = MdlAuto.StrUserName;
                        digit();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        PnlPendingGRN.SendToBack();
                        PnlPendingGRN.Visible = false;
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
                SW.SetFunctionalrights("R & D", "Supplier Inspection");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    Dt2.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    GrdRecInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    TxtAccQty.ReadOnly = false;
                    TxtCondAcptQty.ReadOnly = false;
                    digit();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    FillGrid();
                    TxtInspBy.Text = MdlAuto.StrUserName;
                    TxtLocationCode.Focus();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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
                TxtInsp1.Clear();
                FillGrid();
                TxtInsp1.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDRecInsp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Receiving Inspection", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Receiving Inspection", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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

        private void TxtInsp1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("INSPNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtInsp1.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.RnDGETSUPPINSPDelete("SelectHd", TxtInsp1.Text);
                    int rows = dt.Rows.Count;
                    GrdRecp1.Rows.Clear();
                    for (int i = 0; i < rows; i++)
                    {
                        GrdRecp1.Rows.Add();
                        GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                        GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                        GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
                        GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                        GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                        GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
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
            label7.Visible = true;
        }

        private void TxtInsp1_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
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
                    DtData1.Rows.Add(DRow2);
                    DtAllocate1 = DtData1;
                }
                GrdRecInsp.Visible = true;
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
                GrdRecInsp.Visible = true;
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
                TotSlQty = Convert.ToDouble(TxtSlAccpQty.Text) + Convert.ToDouble(TxtSlRejQty.Text) + Convert.ToDouble(TxtSlCondAcpt.Text) + Convert.ToDouble(TxtSlRework.Text);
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
                        if ((Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[4].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[5].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[6].Value) == true) || (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[7].Value) == true))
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

            if (GrdGrnSlMain.CurrentCell.ColumnIndex == 4 || GrdGrnSlMain.CurrentCell.ColumnIndex == 5 || GrdGrnSlMain.CurrentCell.ColumnIndex == 6 || GrdGrnSlMain.CurrentCell.ColumnIndex == 7)
            {
                if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[5].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[4].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[6].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[7].Value = false;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.CurrentRow.Cells[7].Selected) == true)
                {
                    GrdGrnSlMain.CurrentRow.Cells[5].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[6].Value = false;
                    GrdGrnSlMain.CurrentRow.Cells[4].Value = false;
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

                TxtSlAccpQty.Text = count.ToString();
                TxtSlRejQty.Text = count3.ToString();
                TxtSlCondAcpt.Text =  count1.ToString();
                TxtSlRework.Text = count2.ToString();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                        TxtPendingGrn.Text = PndGRN.ToString();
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
                    PendingGRNFill();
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
            DTPndGRn = BL.RnDGETSUPPINSPDelete("FillPendingGRN", TxtLocationCode.Text);
            GrdPndGRN.Rows.Clear();
            for (int i = 0; i < DTPndGRn.Rows.Count; i++)
            {
                GrdPndGRN.Rows.Add();
                GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["SupplierCode"].ToString();
                GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["SupplierName"].ToString();
                GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["QTY"].ToString();
            }
        }

        private void GrdPndGRN_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPndGRN);
        }

        private void GrdPndGRN_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdPndGRN.CurrentCell.ColumnIndex == 9 && Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value) != "")
            {
                PnlPendingGRN.Visible = false;
                PnlPendingGRN.SendToBack();
                TxtSuppCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value);
                TxtSuppName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[1].Value);

                TxtGrnNo.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value);
                TxtGrnDate.Text = (Convert.ToDateTime(GrdPndGRN.CurrentRow.Cells[3].Value).ToString("dd/MM/yyyy"));
                TxtGroupCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value);
                TxtItemCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value);
                TxtItemName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[6].Value);
                TxtGRNQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[7].Value);
                TxtPendingGrn.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                //TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItem", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value), "", "", "", "");
                TxtUom.Text = SW.SWGet_Name("Uom", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value));

                
                //TxtAccptQty.Text = SW.SWGet_NameTwo("ReceivedQty", "Tbl_SupGrnDt", "GrnNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar2);
                // TxtRejQty.Text = SW.SWGet_NameTwo("RejectedQty", "Tbl_SupGrnDt", "GrnNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar2);
                TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value));
                TxtBillNo.Text = SW.SWGet_Name("DCNo", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value));
                if (Convert.ToString(SW.SWGet_Name("DCDate", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value))) == "")
                {
                    TxtBillDate.Text = "";
                }
                else
                {
                    TxtBillDate.Text = Convert.ToDateTime(SW.SWGet_Name("DCDate", "Tbl_SupGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value))).ToString("dd/MM/yyyy");
                }
                GrdRecInsp.Rows.Clear();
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

        protected void AddPndGRNList()
        {
            SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from VIWRnDSUPPGRNPND a,Tbl_SupGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.LocationCode = '" + TxtLocationCode.Text + "'", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Supplier Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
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
                    GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["SupplierCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["SupplierName"].ToString();
                    GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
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

        private void BtnPndGRN_Click(object sender, EventArgs e)
        {
            TxtSearch.Clear();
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
                DataTable dta = new DataTable();
                string slapllicable = "";
                dta = BL.RnDSelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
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
            SW.SWNumeric(Convert.ToString(TxtCondAcptQty.Text), e);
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
                            TxtRejQty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)).ToString();
                            TxtReturnParty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)).ToString();
                        }
                        else
                        {
                            TxtRejQty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)).ToString();
                            TxtReturnParty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)).ToString();
                        }
                    }
                    
                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtCondAcptQty.Text))
                    {
                        DeviationSum = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text);

                        if (Convert.ToDouble(TxtAccQty.Text) > DeviationSum)
                        {
                            MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty : Balance Issue Qty is - '" + DeviationSum + "'", SW.strCompanyName);
                            TxtAccQty.Text = DeviationSum.ToString();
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
            SW.SWNumeric(Convert.ToString(TxtReturnParty.Text), e);
        }

        private void TxtReturnParty_Validated(object sender, EventArgs e)
        {
            if (TxtReturnParty.Text != "")
            {
                digit();
                Double Rework = 0;
                if (TxtReworkQty.Text != "")
                {
                    if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtReworkQty.Text))
                    {
                        Rework = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text);
                        if (Convert.ToDouble(TxtReturnParty.Text) > Rework)
                        {
                            MessageBox.Show("Return To Party Qty Should not Greater Then Rejection Qty : Balance Rejection Qty is - '" + Rework + "'", SW.strCompanyName);
                            TxtReturnParty.Text = Rework.ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Return To Party Qty Should not Greater Then Rejection Qty", SW.strCompanyName);
                        TxtReturnParty.Text = "0";
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtReturnParty.Text) > Convert.ToDouble(TxtRejQty.Text))
                    {
                        MessageBox.Show("Return To Party Qty Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
                        TxtReturnParty.Text = TxtRejQty.Text;
                    }
                }
            }
        }

        private void TxtReworkQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtReworkQty.Text), e);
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
                        ReturnParty = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReturnParty.Text);

                        if (Convert.ToDouble(TxtReworkQty.Text) > ReturnParty)
                        {
                            MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty : Rejection Qty is - '" + ReturnParty + "'", SW.strCompanyName);
                            TxtReworkQty.Text = ReturnParty.ToString();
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
                    TxtReturnParty.Text = (Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)).ToString();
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
                //GrdRecInsp.Visible = false;
                //SW.SWTxtBoxVisibleFalse(this);
                //SW.SWLabelVisibleFalse(this);
                //BtnRejReason.Visible = false;
                //LblDelRow.Visible = false;
                //GrdRecInsp.Visible = false;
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
                //GrdRecInsp.Visible = false;
                //SW.SWTxtBoxVisibleFalse(this);
                //SW.SWLabelVisibleFalse(this);
                //BtnRejReason.Visible = false;
                //LblDelRow.Visible = false;
                //GrdRecInsp.Visible = false;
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
                //GrdRecInsp.Visible = false;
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
                    TxtCondAcptQty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text)).ToString();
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
                            TxtRejQty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)).ToString();
                            TxtReturnParty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)).ToString();
                        }
                        else
                        {
                            TxtRejQty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)).ToString();
                            TxtReturnParty.Text = (Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)).ToString();
                        }
                    }
                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtAccQty.Text))
                    {
                        AccQty = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text);

                        if (Convert.ToDouble(TxtCondAcptQty.Text) > AccQty)
                        {
                            MessageBox.Show("Deviation Qty Should not Greater Then Issue Qty : Balance Issue Qty is - '" + AccQty + "'", SW.strCompanyName);
                            TxtCondAcptQty.Text = AccQty.ToString();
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
            if (TxtReworkQty.Text !="")
            {
                if (Convert.ToDouble(TxtReworkQty.Text) > 0)
                {
                    BtnRewrk.Enabled = true;
                    TxtReturnParty.Text = (Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)).ToString();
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
                    count = Convert.ToDouble(GrdReworkReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdReworkReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdReworkReason.Rows[i].Cells[2].Value = 0.00;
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
                    DRowRework["ReworkREASONCODE"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[0].Value);
                    DRowRework["ReworkQTY"] = Convert.ToString(GrdReworkReason.Rows[i].Cells[2].Value);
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
                        Callsearch("ReworkREASON");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    Callsearch("ReworkREASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSUPPINSP");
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


            return ChkQty;
        }
    }
}