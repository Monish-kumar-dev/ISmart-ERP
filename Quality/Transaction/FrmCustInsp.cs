using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Data.OleDb;
using System.Windows.Forms;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmCustInsp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable Dt2;
        DataRow DRow2;
        DataRow DRow3;
        DataRow DRow4;
        DataRow DRowSl;
        DataTable LockDt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocateSl = new DataTable();
        DataTable DtAllocateLotNo = new DataTable();
        private ReportDocument RptOut;
        DataRow DRowRework;
        DataRow DRowAcpt;
        DataRow DRowCondAcpt;
        DataRow DRowLotNo;
        DataTable DTReworkData = new DataTable();
        DataTable DTAcptData = new DataTable();
        DataTable DTCondAcptData = new DataTable();
        DataTable DTReworkAllocate = new DataTable();
        DataTable DTAcptAllocate = new DataTable();
        DataTable DTCondAcptAllocate = new DataTable();
        DataTable dtSl = new DataTable();
        DataTable DtDataLotNo = new DataTable();
        DataTable DTBinNoData = new DataTable();
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmCustInsp()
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
                        _intIncNo = SW.SWGetMaxCode1("Tbl_CustInspHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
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
                        _intIncNo = SW.SWGetMaxCode1("Tbl_CustInspHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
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

                    DRow["min"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[17].Value);
                    DRow["max"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[18].Value);

                    DRow["Remarks"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[19].Value);
                    DRow["Type"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[20].Value);
                    DRow["slno"] = Convert.ToInt32(i + 1);
                    Dt2.Rows.Add(DRow);
                    DtAllocate = Dt2;
                }
                DtAllocate1 = DtData1;
                //DtAllocateSl = dtSl;
                DTCondAcptAllocate = DTCondAcptData;
                DTReworkAllocate = DTReworkData;
                DtAllocateLotNo = DtDataLotNo;

                int ChkRetGrn = 0;
                if (chkRetGrn.Checked == true)
                {
                    ChkRetGrn = 1;
                }
                else
                {
                    ChkRetGrn = 0;
                }

                DtInsert = BL.GETCUSTINSPHD(Flagtype, com.ToString(), TxtInspDate.Text, TxtAccYear.Text,
                TxtInspNo.Text, TxtSuppCode.Text, TxtGrnNo.Text, TxtGrnDate.Text,
                TxtGroupCode.Text, TxtItemCode.Text, TxtUom.Text,
                TxtGRNQty.Text, TxtInspQty.Text, TxtRejQty.Text, TxtInspBy.Text, TxtAppBy.Text, TxtCertNo.Text,
                TxtCertDate.Text, TxtBillNo.Text, TxtBillDate.Text, TxtRemarks.Text,
                SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
                DtAllocate, DtAllocate1, TxtLocationCode.Text, TxtAccQty.Text, TxtCondAcptQty.Text,
                TxtReturnParty.Text, TxtReworkQty.Text, TxtPendingGrn.Text, DTCondAcptAllocate, DTReworkAllocate, CmbType.Text, ChkRetGrn, TxtSampQty.Text, TxtCert1.Text, TxtCert2.Text, TxtCert3.Text, TxtCert4.Text, TxtCert5.Text, DtAllocateLotNo);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Inspection No" + " " + Convert.ToString(TxtInspNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtInspNo.ReadOnly = true;
                    Dt2.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    GrdCondReason.Rows.Clear();
                    DtDataLotNo.Rows.Clear();
                    GrdRecInsp.Rows.Clear();
                    GrdGrnSlMain.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    TxtAccQty.ReadOnly = false;
                    TxtCondAcptQty.ReadOnly = false;
                    digit();
                    chkRetGrn.Checked = false;
                    TxtCert1.Clear();
                    TxtCert2.Clear();
                    TxtCert3.Clear();
                    TxtCert4.Clear();
                    TxtCert5.Clear();
                    /// FillGrid();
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
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "REASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ReworkREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "ReworkREASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "CondAcptREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "CondAcptREASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SUPPLIER":
                        if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked == false)
                        {
                            SW.SWComSearch("select Distinct CustomerCode,CustomerName from ViwCustGrnPnd where  LocationCode='" + TxtLocationCode.Text + "'", "SUPPLIER", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked == true)
                        {
                            SW.SWComSearch("select Distinct SupplierCode,SupplierName from ViwRetGrnCustInspPnd where  LocationCode='" + TxtLocationCode.Text + "'", "SUPPLIER", "SupplierCode", "SupplierName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (MdlAuto.StrSelectedTab == 1)
                        {
                            SW.SWComSearch("select Distinct SupplierCode,SupplierName from ViwCustGrnPnd where  LocationCode='" + TxtLocationCode.Text + "'", "SUPPLIER", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                            //SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from VIWSUPPGRNPND a,Tbl_SupGrnDt b  where  a.GrnNo=b.GrnNo and a.itemcode=b.itemcode  and LEFT(a.ItemCode,2)<>'AD' and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "'", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                            SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwCustGrnPnd a,Tbl_CustGrnDt b  where  a.GrnNo=b.GrnNo and a.itemcode=b.itemcode   and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.CustomerCode='" + TxtSuppCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) and  a.ItemCode in (select distinct  ItemCode  from ViwItemAllDetails  where Inspection=1)", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");

                        }
                        else if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked == true)
                        {
                            //SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b where  a.GrnNo=b.GrnNo and a.itemcode=b.itemcode  and LEFT(a.ItemCode,2)<>'AD' and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "'", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                            SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty,a.QTY from ViwRetGrnCustInspPnd a,Tbl_RetGrnDt b where  a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");

                        }
                        else if (MdlAuto.StrSelectedTab == 1)
                        {
                            //SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from VIWSUPPGRNPND a,Tbl_SupGrnDt b  where  a.GrnNo=b.GrnNo and a.itemcode=b.itemcode  and LEFT(a.ItemCode,2)='AD' and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupplierCode='" + TxtSuppCode.Text + "'", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                            SW.SWComSearch("select distinct a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwCustGrnPnd a,Tbl_CustGrnDt b  where  a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.CustomerCode='" + TxtSuppCode.Text + "' and  a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEM", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubGroup", "Group Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");

                        }
                        break;



                    case "Location":
                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "selectGroup":

                        if (chkRetGrn.Checked == true)
                        {
                            if (TxtsItemName.Text == "")
                            {
                                SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwRetGrnInspPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwRetGrnInspPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode ='" + TxtSItemCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (chkRetGrn.Checked == false)
                        {
                            if (TxtsItemName.Text == "")
                            {
                                SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwCustGrnPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwCustGrnPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.ItemCode ='" + TxtSItemCode.Text + "' and a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "selectItem":
                        if (chkRetGrn.Checked == true)
                        {

                            if (TxtGrpName.Text == "")
                            {
                                SW.SWComSearch("select distinct ItemCode,ItemName  from ViwRetGrnInspPnd where LocationCode='" + TxtLocationCode.Text + "'", "selectItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwRetGrnInspPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and b.MainGroup ='" + TxtGrpCode.Text + "' and a.ItemCode=b.ItemCode", "selectItem", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (chkRetGrn.Checked == false)
                        {

                            if (TxtGrpName.Text == "")
                            {
                                SW.SWComSearch("select distinct ItemCode,ItemName  from ViwCustGrnPnd where LocationCode='" + TxtLocationCode.Text + "'", "selectItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwCustGrnPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and b.MainGroup ='" + TxtGrpCode.Text + "' and a.ItemCode=b.ItemCode", "selectItem", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "INSPNO":
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SuppCode", "Party Code", "c.PartyName", "Party Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and C.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and A.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and C.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  C.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  C.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "'  and  C.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "'  and  C.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and  C.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,a.CustCode,c.CustomerName,a.GRNNo,a.ItemCode,b.ItemName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and  a.LocationCode='" + txtLocation1.Text + "'  and  C.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.CustCode", "Customer Code", "c.CustomerName", "Customer Name", "a.GRNNo", "GRN No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "", 0, "");
                        }
                        break;

                    case "Item1":
                                            
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and C.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer  Part No ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and C.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        } 
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  C.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  C.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  C.CustomerName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  C.CustomerName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and  c.CustomerName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;

                    case "Supplier1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.CustCode,c.CustomerName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.CustCode", "c.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;

                    case "Grn1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and  a.LocationCode='" + txtLocation1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;

                    case "Location1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and b.ItemName='" + txtItem1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "d.LocationName", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.GRNNo='" + txtGrn1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_CustInspHd a ,tbl_Itemhd b,Tbl_CustomerHt c,Tbl_Location d where a.LocationCode=d.LocationCode and a.ItemCode=b.ItemCode and a.CustCode=c.CustomerCode and  a.InspNo='" + TxtInsp1.Text + "' and  a.GRNNo='" + txtGrn1.Text + "'  and  b.ItemName='" + txtItem1.Text + "' and c.CustomerName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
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
                        GrdRecInsp.Rows.Clear();
                        digit();
                        break;

                    case "ITEM":
                        if (Check(FrmView.listvar) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable Dt = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectCustinsp", Dt, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", FrmView.listvar, "Type", "Customer Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", FrmView.listvar);
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == false)
                                {
                                    MessageBox.Show("This GRN No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                                    return;
                                }
                                else
                                {

                                    TxtGrnNo.Text = FrmView.listvar;
                                    TxtGrnDate.Text = (Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy"));
                                    TxtGroupCode.Text = FrmView.ListSubVar1;
                                    TxtItemCode.Text = FrmView.ListSubVar2;
                                    TxtItemName.Text = FrmView.ListSubVar3;
                                    TxtGRNQty.Text = FrmView.ListSubVar4;
                                    TxtPendingGrn.Text = FrmView.ListSubVar5;
                                    TxtAccQty.Clear();
                                    TxtCondAcptQty.Clear();
                                    TxtRejQty.Clear();
                                    TxtReworkQty.Clear();
                                    TxtReturnParty.Clear();
                                    TxtInspQty.Clear();
                                    digit();
                                    DtData1.Rows.Clear();
                                    DTCondAcptData.Rows.Clear();
                                    DTReworkData.Rows.Clear();
                                    dtSl.Rows.Clear();
                                    GrdRejReason.Rows.Clear();
                                    GrdCondReason.Rows.Clear();
                                    GrdRecInsp.Rows.Clear();
                                    string Entrydate = SW.SWGet_Name("EntryDate", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar);
                                    string Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                                    if (Time == "12:00 AM")
                                    {
                                        TxtGrnTime.Text = "";
                                    }
                                    else
                                    {
                                        TxtGrnTime.Text = Time;
                                    }


                                    TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar2, "", "", "", "");
                                    TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", FrmView.ListSubVar1);
                                    TxtBillNo.Text = SW.SWGet_Name("DCNo", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar);
                                    if (Convert.ToString(SW.SWGet_Name("DCDate", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar)) == "")
                                    {
                                        TxtBillDate.Text = "";
                                    }
                                    else
                                    {
                                        TxtBillDate.Text = Convert.ToDateTime(SW.SWGet_Name("DCDate", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar)).ToString("dd/MM/yyyy");
                                    }
                                    GrdRecInsp.Rows.Clear();


                                    DisplayMaterial(FrmView.ListSubVar1, FrmView.ListSubVar2);

                                    digit();

                                }

                            }

                            else
                            {

                                MessageBox.Show("This GRN No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                                return;
                            }
                        }

                        else
                        {
                            TxtGrnNo.Text = FrmView.listvar;
                            TxtGrnDate.Text = (Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy"));
                            TxtGroupCode.Text = FrmView.ListSubVar1;
                            TxtItemCode.Text = FrmView.ListSubVar2;
                            TxtItemName.Text = FrmView.ListSubVar3;
                            TxtGRNQty.Text = FrmView.ListSubVar4;
                            TxtPendingGrn.Text = FrmView.ListSubVar5;
                            TxtAccQty.Clear();
                            TxtCondAcptQty.Clear();
                            TxtRejQty.Clear();
                            TxtReworkQty.Clear();
                            TxtReturnParty.Clear();
                            TxtInspQty.Clear();
                            digit();
                            DtData1.Rows.Clear();
                            DTCondAcptData.Rows.Clear();
                            DTReworkData.Rows.Clear();
                            dtSl.Rows.Clear();
                            GrdRejReason.Rows.Clear();
                            GrdCondReason.Rows.Clear();
                            GrdRecInsp.Rows.Clear();
                            string Entrydate = SW.SWGet_Name("EntryDate", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar);
                            string Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                            if (Time == "12:00 AM")
                            {
                                TxtGrnTime.Text = "";
                            }
                            else
                            {
                                TxtGrnTime.Text = Time;
                            }

                            TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar2, "", "", "", "");
                            TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", FrmView.ListSubVar1);
                            TxtBillNo.Text = SW.SWGet_Name("DCNo", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar);
                            if (Convert.ToString(SW.SWGet_Name("DCDate", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar)) == "")
                            {
                                TxtBillDate.Text = "";
                            }
                            else
                            {
                                TxtBillDate.Text = Convert.ToDateTime(SW.SWGet_Name("DCDate", "Tbl_CustGrnHd", "GrnNo", FrmView.listvar)).ToString("dd/MM/yyyy");
                            }
                            GrdRecInsp.Rows.Clear();
                            DisplayMaterial(FrmView.ListSubVar1, FrmView.ListSubVar2);

                            digit();
                        }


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
                dtmatdisp = BL.GETCUSTINSPDelete("DisplayMaterial", MaterialName, "", "", "", "", "", "", "", "", "", "", "");
                GrdRecInsp.Rows.Clear();

                if (dtmatdisp.Rows.Count > 0)
                {
                    for (int i = 0; i < dtmatdisp.Rows.Count; i++)
                    {
                        GrdRecInsp.Rows.Add();
                        GrdRecInsp.Rows[i].Cells[0].Value = dtmatdisp.Rows[i]["Characterstics"].ToString();
                        GrdRecInsp.Rows[i].Cells[1].Value = dtmatdisp.Rows[i]["Specification"].ToString();
                        GrdRecInsp.Rows[i].Cells[2].Value = dtmatdisp.Rows[i]["Tolerancemin"].ToString();
                        GrdRecInsp.Rows[i].Cells[3].Value = dtmatdisp.Rows[i]["ToleranceMax"].ToString();
                        GrdRecInsp.Rows[i].Cells[4].Value = dtmatdisp.Rows[i]["MethodCheck"].ToString();
                        GrdRecInsp.Rows[i].Cells[18].Value = dtmatdisp.Rows[i]["Type"].ToString();
                        GrdRecInsp.Rows[i].Cells[0].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[1].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[2].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[3].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[4].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[18].ReadOnly = true;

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
                ds = BL.GETCUSTINSPDelete(Type, INSPNO, "", "", "", "", "", "", "", "", "", "", "");
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    TxtSuppCode.Text = ds.Rows[0]["CustCode"].ToString();
                    TxtSuppName.Text = SW.SWGet_Name("CustomerName", "viwAllvendors", "CustomerCode", TxtSuppCode.Text);
                    TxtGrnNo.Text = ds.Rows[0]["GRNNO"].ToString();
                    if (ds.Rows[0]["ChkRetGRn"].ToString() == "1")
                    {
                        chkRetGrn.Checked = true;
                    }
                    else
                    {
                        chkRetGrn.Checked = false;
                    }
                    chkRetGrn.Enabled = false;
                    string Entrydate = "";
                   
                    if (chkRetGrn.Checked == false)
                    {
                         Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SupGrnHd", "GrnNo", TxtGrnNo.Text);
                    }
                    else
                    {
                        Entrydate = SW.SWGet_Name("EntryDate", "Tbl_RetGrnHd", "GrnNo", TxtGrnNo.Text);
                    }

                    string Time = Entrydate.ToString();
                    if (Entrydate != "")
                    {
                         Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                    }
                    else
                    {
                         Time = "";
                    }
                    if (Time == "12:00 AM")
                    {
                        TxtGrnTime.Text = "";
                    }
                    else
                    {
                        TxtGrnTime.Text = Time;
                    }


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
                    if (ds.Rows[0]["CertNo1"].ToString() == "")
                    {
                        TxtCert1.Text = "";
                    }
                    else
                    {
                        TxtCert1.Text = ds.Rows[0]["CertNo1"].ToString();
                    }
                    if (ds.Rows[0]["CertNo2"].ToString() == "")
                    {
                        TxtCert2.Text = "";
                    }
                    else
                    {
                        TxtCert2.Text = ds.Rows[0]["CertNo2"].ToString();
                    }
                    if (ds.Rows[0]["CertNo3"].ToString() == "")
                    {
                        TxtCert3.Text = "";
                    }
                    else
                    {
                        TxtCert3.Text = ds.Rows[0]["CertNo3"].ToString();
                    }
                    if (ds.Rows[0]["CertNo4"].ToString() == "")
                    {
                        TxtCert4.Text = "";
                    }
                    else
                    {
                        TxtCert4.Text = ds.Rows[0]["CertNo4"].ToString();
                    }
                    if (ds.Rows[0]["CertNo5"].ToString() == "")
                    {
                        TxtCert5.Text = "";
                    }
                    else
                    {
                        TxtCert5.Text = ds.Rows[0]["CertNo5"].ToString();
                    }
                    CmbType.Text = ds.Rows[0]["InspType"].ToString();
                    TxtSampQty.Text = ds.Rows[0]["SampleQty"].ToString();
                  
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
                ds = BL.GETCUSTINSPDelete(Type, INSPNO, "", "", "", "", "", "", "", "", "", "", "");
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
                        GrdRecInsp.Rows[i].Cells[17].Value = ds.Rows[i]["min"].ToString();
                        GrdRecInsp.Rows[i].Cells[18].Value = ds.Rows[i]["max"].ToString();
                        GrdRecInsp.Rows[i].Cells[19].Value = ds.Rows[i]["Remarks"].ToString();
                        GrdRecInsp.Rows[i].Cells[20].Value = ds.Rows[i]["Type"].ToString();
                        if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", ds.Rows[i]["Charact"].ToString(),
                            "Specification", ds.Rows[i]["Parameter"].ToString(), "ItemCode", TxtItemCode.Text) == false)
                        {
                            GrdRecInsp.Rows[i].Cells[0].ReadOnly = true;
                            GrdRecInsp.Rows[i].Cells[1].ReadOnly = true;
                            GrdRecInsp.Rows[i].Cells[2].ReadOnly = true;
                            GrdRecInsp.Rows[i].Cells[3].ReadOnly = true;
                            GrdRecInsp.Rows[i].Cells[4].ReadOnly = true;
                            GrdRecInsp.Rows[i].Cells[5].ReadOnly = true;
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
                DtData1 = BL.GETCUSTINSPDelete(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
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
                DTCondAcptData = BL.GETCUSTINSPDelete(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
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
                DTReworkData = BL.GETCUSTINSPDelete(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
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
                if (TxtInspDate.Text.Length < 10)
                {
                    SW.IsDate(TxtInspDate.Text);
                    TxtInspDate.Clear();
                }
                else
                {
                    if (SW1.ValidateLeafYear(TxtInspDate) == false)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtInspDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("Inspection Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtInspDate.Clear();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid date");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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

                    double OldQty = Convert.ToDouble(SW.SWGetTblFld("InspectionQty", "Tbl_CustInspHd", "InspNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text, "", "", "", ""));
                    string PendingGRN = "";
                    if (chkRetGrn.Checked == true)
                    {
                        PendingGRN = SW.SWGet_NameTwo("QTY", "ViwRetGrnCustInspPnd", "GrnNo", TxtGrnNo.Text, "ItemCode", TxtItemCode.Text);
                    }
                    else if (chkRetGrn.Checked == false)
                    {
                        PendingGRN = SW.SWGet_NameTwo("QTY", "ViwCustGrnPnd", "GrnNo", TxtGrnNo.Text, "ItemCode", TxtItemCode.Text);
                    }


                    if (string.IsNullOrEmpty(PendingGRN))
                    {
                        PendingGRN = "0.0";
                    }

                    if ((Convert.ToDouble(PendingGRN) + Convert.ToDouble(OldQty)) < Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Inspection Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtPendingGrn.Text = Math.Round(Convert.ToDecimal(PendingGRN), 2).ToString();
                        TxtInspQty.Focus();
                        return;
                    }
                    else
                    {
                        Double PndIssue;
                        PndIssue = Convert.ToDouble(PendingGRN) - Convert.ToDouble(TxtInspQty.Text);
                        TxtPendingGrn.Text = Math.Round(Convert.ToDecimal(PndIssue), 2).ToString();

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
                        //        dt = BL.SelectSuppInsp("Insp", TxtGrnNo.Text, TxtItemCode.Text);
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
                        //}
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
            //try
            //{
            //    Callsearch("INSPBY");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
            //LblHelp1.Visible = false;
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SW.CopyAndPaste(GrdRecInsp, e);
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


                //    DataTable dta = new DataTable();
                //    string slapllicable = "";
                //    dta = BL.SelectSuppInsp("ItemSlApplication", "", TxtItemCode.Text);
                //    if (dta.Rows.Count > 0)
                //    {
                //        slapllicable = dta.Rows[0]["SerialNoApplicable"].ToString();
                //    }
                //    if (slapllicable == "Yes")
                //    {
                //        groupBox1.Visible = false;
                //        groupBox2.Visible = false;
                //        groupBox3.Visible = false;
                //        GrbReason.Visible = false;
                //        PnlGrnserial.Visible = true;

                //        TxtSlItemCode.Text = TxtItemCode.Text;
                //        TxtSlItemName.Text = TxtItemName.Text;
                //        if (BtnSubmit.Text == "&Submit")
                //        {
                //            DataTable dt = new DataTable();
                //            dt = BL.SelectSuppInsp("Insp", TxtGrnNo.Text, TxtItemCode.Text);
                //            GrdGrnSlMain.Rows.Clear();
                //            if (dt.Rows.Count > 0)
                //            {
                //                for (int i = 0; i < dt.Rows.Count; i++)
                //                {
                //                    GrdGrnSlMain.Rows.Add();
                //                    GrdGrnSlMain.Rows[i].Cells[0].Value = dt.Rows[i]["MfgLocationCode"].ToString();
                //                    GrdGrnSlMain.Rows[i].Cells[1].Value = dt.Rows[i]["BatchNo"].ToString();
                //                    GrdGrnSlMain.Rows[i].Cells[2].Value = dt.Rows[i]["SerialNo"].ToString();
                //                    GrdGrnSlMain.Rows[i].Cells[3].Value = dt.Rows[i]["BSlNo"].ToString();
                //                }
                //            }
                //        }
                //        if (dtSl.Rows.Count >= 1)
                //        {
                //            FillInnerGridSl(dtSl, "dtSl");
                //        }
                //    }

                //}

                e.Handled = false;
            }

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
                        Tmpvar = SW.SWGetTblFld("CertNo", "Tbl_CustInspHd", "CustCode", TxtSuppCode.Text, "Accyear", TxtAccYear.Text, "CertNo", TxtCertNo.Text);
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

        private void ArrayvalueValid()
        {
            double[] P = new double[5];
            for (int c = 5; c <= 9; c++)
            {
                if (SW.IsNumericNew(GrdRecInsp.CurrentRow.Cells[c].Value) == true)
                {
                    if (GrdRecInsp.CurrentRow.Cells[c].Value != "" && GrdRecInsp.CurrentRow.Cells[c].Value != null)
                        P[c - 5] = Convert.ToDouble(GrdRecInsp.CurrentRow.Cells[c].Value);
                }
                else
                {
                    P[c - 5] = 0;
                }

            }
            for (int k = 0; k < 5; k++)
            {
                if (P[k] == 0 || P[k] == 0)
                {
                    P[k] = 0;
                    if (P.Max() != 0)
                    {
                        P[k] = P.Max();
                    }
                }
            }
            GrdRecInsp.CurrentRow.Cells["Minimum"].Value = P.Min();
            GrdRecInsp.CurrentRow.Cells["Maximum"].Value = P.Max();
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

                if (GrdRecInsp.RowCount > 0)
                {
                    ArrayvalueValid();
                }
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
                if (GrdRecInsp.RowCount > 0)
                {
                    ArrayvalueValid();
                }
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
                    if (SW.ChkRepeatData("Tbl_CustInspHd", "InspNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                        if (CmbType.Text != "")
                        {

                            StrAction = "Save";

                        }
                        else
                        {
                            MessageBox.Show("Select Inspection Type", SW.strCompanyName);
                            return;
                        }

                    }
                }
                else
                {

                    //if (SW.ChkReverseData("Inspection No", "Tbl_StoreInwardDt", "InspectionNo", Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value), "", "", "Main Store Inward") == false)
                    //{
                    //    StrAction = "Update";
                    //    return;
                    //}

                    //if (MdlAuto.StrUpate == "1")
                    //{
                    //    MessageBox.Show("Update not allow", SW.strCompanyName);
                    //    return;
                    //}
                    StrAction = "Update";
                }
                if (ChkInnerReasonQty() == false)
                {
                    return;
                }
                if (ChkInnerGridRwQty(DTReworkData) == false)
                {
                    return;
                }
                if (ChkInnerGridReturntopartyQty(DtData1) == false)
                {
                    return;
                }


                if (chkRetGrn.Checked == false)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                    if (a == "Yes")
                    {
                        GrdLotNo.Tag = "SNOOO";
                    }
                    else
                    {
                        GrdLotNo.Tag = "OOOOO";
                    }
                }

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdLotNo))
                    {

                        if (SW.SWGridValidate(GrdRecInsp))
                        {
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
                 
                DataTable dt = new DataTable();
                dt = BL.GETCUSTINSPDelete("Fill", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                int rows = dt.Rows.Count;
                if (rows > 0)
                {
                    GrdRecp1.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdRecp1);
                }
                else
                {
                    GrdRecp1.DataSource = dt;
                    GrdRecp1.Refresh();
                }
                    /* for (int i = 0; i < rows; i++)
                     {
                         GrdRecp1.Rows.Add();
                         GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                         GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                         GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["CustCode"].ToString();
                         GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "viwAllvendors", "CustomerCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                         GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                         GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                         GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                     }*/
                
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
                 
                DataTable dt = new DataTable();
                dt = BL.GETCUSTINSPDelete("Fill1", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text);
                int rows = dt.Rows.Count;
                if (rows > 0)
                {
                    GrdRecp1.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdRecp1);
                }
                else
                {
                    GrdRecp1.DataSource = dt;
                    GrdRecp1.Refresh();
                }
                    /* for (int i = 0; i < rows; i++)
                     {
                         GrdRecp1.Rows.Add();
                         GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                         GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                         GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["CustCode"].ToString();
                         GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "viwAllvendors", "CustomerCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                         GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                         GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                         GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                     } */
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdRecp1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
          /*  try
            {
                int selectedrow=GrdRecp1.Row;
                if (Convert.ToString(GrdRecp1[selectedrow,1]) != "" || Convert.ToString(GrdRecp1[selectedrow,1]) != null)
                {
                    if (GrdRecp1.ColSel == 8)
                    {
                        SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        string sp = Convert.ToString(GrdRecp1[selectedrow, 1]);
                        string[] no = sp.Split('/');
                        TxtInspNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        TxtAccYear.Text = no[1];
                        TxtInspDate.Text = SW.SWGet_Name("InspDt", "Tbl_CustInspHd", "InspNo", sp);
                        DisplayHeaderTable("SelectHd", sp);
                        DisplayDtTable("SelectDt", sp);
                        DisplayInner("SelectInner", sp);
                        //DisplayInnerSl("SelectInnerSl", sp);
                        DisplayCondAcptInner("SelectCondAsptInner", sp);
                        DisplayReworkInner("SelectReworkInner", sp);
                        digit();
                        tbRecp.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TxtLocationCode.Focus();
                    }
                    else if (GrdRecp1.ColSel == 9)
                    {
                        StrAction = "Delete";
                        TxtInspNo.Text = Convert.ToString(GrdRecp1[selectedrow, 1]);

                        SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
                        SW.SWFormButtonStatus(this, "Update");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        //if (StrAction == "Delete")
                        //{
                        //    MessageBox.Show("Delete not allow", SW.strCompanyName);
                        //    return;
                        //}

                        //if (SW.ChkReverseData("Inspection No", "Tbl_StoreInwardDt","InspectionNo", Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value), "", "", "Main Store Inward"))
                        //{

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            string sp = Convert.ToString(GrdRecp1[selectedrow, 1]);
                            //DisplayHeaderTable("SelectHd", sp);
                            //DisplayDtTable("SelectDt", sp);
                            //DisplayInner("SelectInner", sp);
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.GETCUSTINSPDelete("Delete", Convert.ToString(GrdRecp1[selectedrow, 1]), "", "", "", "", "", "", "", "", "", "", "");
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
                            chkRetGrn.Checked = false;
                            TxtInspBy.Text = MdlAuto.StrUserName;
                            FillGrid();
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            CodeGen();
                        }

                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }*/
        }

        private void tbRecp_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbRecp.SelectedTab.Text == "Edit")
                {
                    //Dt2.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    DtDataLotNo.Rows.Clear();
                    GrdRecInsp.Rows.Clear();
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
                    SW.SWFormButtonStatus(this, "Cancel");
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid1();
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
                    DtDataLotNo.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        TxtAccQty.ReadOnly = false;
                        TxtCondAcptQty.ReadOnly = false;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtInspBy.Text = MdlAuto.StrUserName;
                        digit();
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
                SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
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
                    DtDataLotNo.Rows.Clear();
                    GrdCondReason.Rows.Clear();
                    GrdRecInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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

        private void TxtInsp1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("INSPNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("INSPNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
            //        dt = BL.GETSUPPINSPDelete("SelectHd", TxtInsp1.Text,"","");
            //        int rows = dt.Rows.Count;
            //        GrdRecp1.Rows.Clear();
            //        for (int i = 0; i < rows; i++)
            //        {
            //            GrdRecp1.Rows.Add();
            //            GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
            //            GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
            //            GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["SuppCode"].ToString();
            //            GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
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
                //SW.SWRowHeaderNo(GrdRecp1);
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
                //SW.SWRowHeaderNo(GrdRecp1);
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
                TxtSlCondAcpt.Text = count1.ToString();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                        TxtPendingGrn.Text = Math.Round(PndGRN, 2).ToString();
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
                    TxtGrpCode.Clear();
                    TxtGrpName.Clear();
                    TxtsItemName.Clear();
                    TxtSItemCode.Clear();
                    PendingGRNFill();
                    TxtAccQty.Clear();
                    TxtCondAcptQty.Clear();
                    TxtRejQty.Clear();
                    TxtReworkQty.Clear();
                    TxtReturnParty.Clear();
                    TxtInspQty.Clear();
                    digit();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DTReworkData.Rows.Clear();
                    dtSl.Rows.Clear();
                    GrdRejReason.Rows.Clear();
                    GrdCondReason.Rows.Clear();
                    GrdRecInsp.Rows.Clear();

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
            DataTable Dt = new DataTable();
            PnlPendingGRN.BringToFront();
            DataTable DTPndGRn = new DataTable();
            DataTable DTPnd = new DataTable();
            if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked == true)
            {
                DTPndGRn = BL.GETCUSTINSPDelete("FillPendingRetGRN", TxtLocationCode.Text, MdlAuto.StrAccFinalDate, "", "", "", "", "", "", "", "", "", "");
            }
            else if (MdlAuto.StrSelectedTab == 0 && chkRetGrn.Checked == false)
            {
                DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGRN", TxtLocationCode.Text, MdlAuto.StrAccFinalDate, "", "", "", "", "", "", "", "", "", "");
            }
            else if (MdlAuto.StrSelectedTab == 1)
            {
                DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGRNAdmin", TxtLocationCode.Text, MdlAuto.StrAccFinalDate, "", "", "", "", "", "", "", "", "", "");
            }
            GrdPndGRN.Rows.Clear();
            //if (chkRetGrn.Checked == false)
            //{
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                    GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["QTY"].ToString();

                    //if (Check(DTPndGRn.Rows[i]["GrnNo"].ToString()) == false)
                    //{
                    //    DataTable dt1 = new DataTable();
                    //    DataTable FlagDt = new DataTable();
                    //    dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                    //    string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                    //    if (flag == "1")
                    //    {
                    //        string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString());
                    //        DateTime RevDate = Convert.ToDateTime(RevisionDate);
                    //        if (RepeatedCheck(RevDate) == true)
                    //        {
                    //            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                    //        }
                    //        else
                    //        {
                    //            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                    //            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                    //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                    //            dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn.Rows[i]["GrnNo"].ToString(), "");

                    //        }

                    //    }

                        //else
                        //{

                        //    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                        //    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                        //    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                        //    DRow3 = DtData3.NewRow();
                        //    DRow3["Type"] = "Customer Inspection";
                        //    DRow3["TransactionNo"] = DTPndGRn.Rows[i]["GrnNo"].ToString();
                        //    DRow3["TransactionDate"] = DTPndGRn.Rows[i]["GrnDate"];
                        //    DRow3["CustomerCode"] = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                        //    DRow3["ItemCode"] = DTPndGRn.Rows[i]["ItemCode"].ToString();
                        //    DRow3["Flag"] = 0;
                        //    DRow3["SINO"] = Convert.ToInt32(i + 1);
                        //    DtData3.Rows.Add(DRow3);
                        //    DtAllocate3 = DtData3;
                        //}
                   // }


                    //else
                    //{
                    //    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    //}


              }

                //Dt = BL.Autolock("CustInspInsert", DtAllocate3, "", "");
                //DtData3.Rows.Clear();
                //DtAllocate3.Rows.Clear();
            //}
            //else
            //{
            //    for (int i = 0; i < DTPndGRn.Rows.Count; i++)
            //    {
            //        GrdPndGRN.Rows.Add();
            //        GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
            //        GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
            //        GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
            //        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
            //        GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
            //        GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
            //        GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
            //        GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
            //        GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["QTY"].ToString();

            //        if (Check(DTPndGRn.Rows[i]["GrnNo"].ToString()) == false)
            //        {
            //            DataTable dt1 = new DataTable();
            //            DataTable FlagDt = new DataTable();
            //            dt1 = BL.Autolock("SelectCustRetinsp", DTPnd, "", "");
            //            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString(), "Type", "Customer Return Inspection");
            //            if (flag == "1")
            //            {
            //                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString());
            //                DateTime RevDate = Convert.ToDateTime(RevisionDate);
            //                if (RepeatedCheck(RevDate) == true)
            //                {
            //                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
            //                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
            //                }
            //                else
            //                {
            //                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
            //                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
            //                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
            //                    dt1 = BL.Autolock("UpdateCustRetinsp", DTPnd, DTPndGRn.Rows[i]["GrnNo"].ToString(), "");

            //                }

            //            }

            //            else
            //            {

            //                GrdPndGRN.Rows[i].Cells[10].Value = "False";
            //                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
            //                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

            //                DRow4 = DtData4.NewRow();
            //                DRow4["Type"] = "Customer Return Inspection";
            //                DRow4["TransactionNo"] = DTPndGRn.Rows[i]["GrnNo"].ToString();
            //                DRow4["TransactionDate"] = DTPndGRn.Rows[i]["GrnDate"];
            //                DRow4["CustomerCode"] = DTPndGRn.Rows[i]["CustomerCode"].ToString();
            //                DRow4["ItemCode"] = DTPndGRn.Rows[i]["ItemCode"].ToString();
            //                DRow4["Flag"] = 0;
            //                DRow4["SINO"] = Convert.ToInt32(i + 1);
            //                DtData4.Rows.Add(DRow4);
            //                DtAllocate4 = DtData4;
            //            }
            //        }


            //        else
            //        {
            //            GrdPndGRN.Rows[i].Cells[10].Value = "True";
            //        }


            //    }

            //    Dt = BL.Autolock("CustRetInspInsert", DtAllocate4, "", "");
            //    DtData4.Rows.Clear();
            //    DtAllocate4.Rows.Clear();
            //}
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
                    TxtSuppCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value);
                    TxtSuppName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[1].Value);

                    TxtGrnNo.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value);
                    TxtGrnDate.Text = (Convert.ToDateTime(GrdPndGRN.CurrentRow.Cells[3].Value).ToString("dd/MM/yyyy"));
                    string Entrydate = "";  
                  if (chkRetGrn.Checked == false)
                    {
                         Entrydate = SW.SWGet_Name("EntryDate", "Tbl_CustGrnHd", "GrnNo", TxtGrnNo.Text);
                    }
                    else if (chkRetGrn.Checked == true)
                    {
                         Entrydate = SW.SWGet_Name("EntryDate", "Tbl_RetGrnHd", "GrnNo", TxtGrnNo.Text);
                    }

                    string Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                    if (Time == "12:00 AM")
                    {
                        TxtGrnTime.Text = "";
                    }
                    else
                    {
                        TxtGrnTime.Text = Time;
                    }

                    TxtGroupCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value);
                    TxtItemCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value);
                    TxtItemName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[6].Value);
                    TxtGRNQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                    TxtPendingGrn.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[9].Value);
                    //TxtUom.Text = SW.SWGetTblFld("Uom", "ViwItem", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value), "", "", "", "");
                    TxtUom.Text = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value));


                    //TxtAccptQty.Text = SW.SWGet_NameTwo("ReceivedQty", "Tbl_SupGrnDt", "GrnNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar2);
                    // TxtRejQty.Text = SW.SWGet_NameTwo("RejectedQty", "Tbl_SupGrnDt", "GrnNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar2);


                    TxtGroupName.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value));
                    if (chkRetGrn.Checked == false)
                    {
                        TxtBillNo.Text = SW.SWGet_Name("DCNo", "Tbl_CustGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value));
                        if (Convert.ToString(SW.SWGet_Name("DCDate", "Tbl_CustGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value))) == "")
                        {
                            TxtBillDate.Text = "";
                        }
                        else
                        {
                            TxtBillDate.Text = Convert.ToDateTime(SW.SWGet_Name("DCDate", "Tbl_CustGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value))).ToString("dd/MM/yyyy");
                        }
                    }
                    else if (chkRetGrn.Checked == true)
                    {
                        TxtBillNo.Text = SW.SWGet_Name("BillNo", "Tbl_RetGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value));
                        if (Convert.ToString(SW.SWGet_Name("BillDate", "Tbl_RetGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value))) == "")
                        {
                            TxtBillDate.Text = "";
                        }
                        else
                        {
                            TxtBillDate.Text = Convert.ToDateTime(SW.SWGet_Name("BillDate", "Tbl_RetGrnHd", "GrnNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value))).ToString("dd/MM/yyyy");
                        }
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
                if (chkRetGrn.Checked == true)
                {
                    SW.SWComSearch("select distinct a.SupplierCode as CustomerCode,a.SupplierName as CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                }
                else if (chkRetGrn.Checked == false)
                {
                    SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwCustGrnPnd a,Tbl_CustGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.CustomerName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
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
                DataTable DTPnd = new DataTable();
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
                        GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();
                        GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();

                        if (Check(ds.Tables[0].Rows[i]["GrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateCustinsp", DTPnd, ds.Tables[0].Rows[i]["GrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }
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
                if (TxtGrpCode.Text != "" && TxtSItemCode.Text == "")
                {
                    if (chkRetGrn.Checked == true)
                    {
                        SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                    }
                    else if (chkRetGrn.Checked == false)
                    {
                        SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwCustGrnPnd a,Tbl_CustGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.CustomerName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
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
                    DataTable DTPnd = new DataTable();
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
                            GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                            GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                            if (Check(ds.Tables[0].Rows[i]["GrnNo"].ToString()) == false)
                            {
                                DataTable dt1 = new DataTable();
                                DataTable FlagDt = new DataTable();
                                dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                                string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                                if (flag == "1")
                                {
                                    string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString());
                                    DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                    if (RepeatedCheck(RevDate) == true)
                                    {
                                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                        GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                    }
                                    else
                                    {
                                        GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                        GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                        //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                        dt1 = BL.Autolock("UpdateCustinsp", DTPnd, ds.Tables[0].Rows[i]["GrnNo"].ToString(), "");

                                    }

                                }

                                else
                                {

                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                   // GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                                    //DRow3 = DtData3.NewRow();
                                    //DRow3["Type"] = "Supplier Inspection";
                                    //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                                    //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["GrnDate"];
                                    //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SupplierCode"].ToString();
                                    //DRow3["Flag"] = 0;
                                    //DRow3["SINO"] = Convert.ToInt32(i + 1);
                                    //DtData3.Rows.Add(DRow3);
                                    //DtAllocate3 = DtData3;
                                }
                            }


                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                            }
                        }
                        //LockDt = BL.Autolock("SupInspInsert", DtAllocate3, "");
                        //DtData3.Rows.Clear();
                        //DtAllocate3.Rows.Clear();
                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                else if (TxtSItemCode.Text != "" && TxtGrpCode.Text == "")
                {
                    if (chkRetGrn.Checked == true)
                    {
                        SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                    }
                    else if (chkRetGrn.Checked == false)
                    {
                        SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwCustGrnPnd a,Tbl_CustGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.CustomerName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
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
                    DataTable DTPnd = new DataTable();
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
                            GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                            GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                            if (Check(ds.Tables[0].Rows[i]["GrnNo"].ToString()) == false)
                            {
                                DataTable dt1 = new DataTable();
                                DataTable FlagDt = new DataTable();
                                dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                                string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                                if (flag == "1")
                                {
                                    string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString());
                                    DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                    if (RepeatedCheck(RevDate) == true)
                                    {
                                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                        GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                    }
                                    else
                                    {
                                        GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                        GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                        //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                        dt1 = BL.Autolock("UpdateCustinsp", DTPnd, ds.Tables[0].Rows[i]["GrnNo"].ToString(), "");

                                    }

                                }

                                else
                                {

                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                                    //DRow3 = DtData3.NewRow();
                                    //DRow3["Type"] = "Supplier Inspection";
                                    //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                                    //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["GrnDate"];
                                    //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SupplierCode"].ToString();
                                    //DRow3["Flag"] = 0;
                                    //DRow3["SINO"] = Convert.ToInt32(i + 1);
                                    //DtData3.Rows.Add(DRow3);
                                    //DtAllocate3 = DtData3;
                                }
                            }


                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                            }
                        }

                    }
                    else
                    {
                        GrdPndGRN.Rows.Clear();
                        LblNoRecordFound.Visible = true;
                    }
                    TxtSearch.Focus();
                }
                else if (TxtSItemCode.Text != "" && TxtGrpCode.Text != "")
                {

                    if (chkRetGrn.Checked == true)
                    {
                        SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty as ReceivedQty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SupplierName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
                    }
                    else if (chkRetGrn.Checked == false)
                    {
                        SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwCustGrnPnd a,Tbl_CustGrnDt b, ViwItemDetails c  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.ItemCode=c.ItemCode and c.MainGroup='" + TxtGrpCode.Text + "' and a.ItemCode='" + TxtSItemCode.Text + "' and  a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.CustomerName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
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
                    DataTable DTPnd = new DataTable();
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
                            GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                            GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                            GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                            if (Check(ds.Tables[0].Rows[i]["GrnNo"].ToString()) == false)
                            {
                                DataTable dt1 = new DataTable();
                                DataTable FlagDt = new DataTable();
                                dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                                string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                                if (flag == "1")
                                {
                                    string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString());
                                    DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                    if (RepeatedCheck(RevDate) == true)
                                    {
                                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                        GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                    }
                                    else
                                    {
                                        GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                        GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                        //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                        dt1 = BL.Autolock("UpdateCustinsp", DTPnd, ds.Tables[0].Rows[i]["GrnNo"].ToString(), "");

                                    }

                                }

                                else
                                {

                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                                    //DRow3 = DtData3.NewRow();
                                    //DRow3["Type"] = "Supplier Inspection";
                                    //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                                    //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["GrnDate"];
                                    //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SupplierCode"].ToString();
                                    //DRow3["Flag"] = 0;
                                    //DRow3["SINO"] = Convert.ToInt32(i + 1);
                                    //DtData3.Rows.Add(DRow3);
                                    //DtAllocate3 = DtData3;
                                }
                            }


                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                            }
                        }
                        //LockDt = BL.Autolock("SupInspInsert", DtAllocate3, "");
                        //DtData3.Rows.Clear();
                        //DtAllocate3.Rows.Clear();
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

            if (chkRetGrn.Checked == true)
            {
                SW.SWComSearch("select distinct a.SupplierCode as CustomerCode,a.SupplierName as CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.Qty,a.QTY from ViwRetGrnInspPnd a,Tbl_RetGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.CustomerName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.Qty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
            }
            else if (chkRetGrn.Checked == false)
            {
                SW.SWComSearch("select distinct a.CustomerCode,a.CustomerName,a.GrnNo,a.GrnDate,a.SubGroup,a.ItemCode,a.ItemName,b.ReceivedQty,a.QTY from ViwCustGrnPnd a,Tbl_CustGrnDt b  where a.GrnNo=b.GrnNo and a.itemcode=b.itemcode and a.LocationCode = '" + TxtLocationCode.Text + "' and a.GrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)  and a.ItemCode in(select ItemCode  from ViwItemAllDetails  where Inspection=1) ", "ITEMK", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.CustomerName", "Customer Name", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.ReceivedQty", "Grn Qty", "a.Qty", "Pending Qty", "", 0, "");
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
            DataTable DTPnd = new DataTable();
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
                    GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["ItemName"].ToString();
                    if (chkRetGrn.Checked == true)
                    {
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["Qty"].ToString();
                    }
                    else
                    {
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["ReceivedQty"].ToString();
                    }
                    GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["QTY"].ToString();
                    if (Check(ds.Tables[0].Rows[i]["GrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["GrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateCustinsp", DTPnd, ds.Tables[0].Rows[i]["GrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                            //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                            //DRow3 = DtData3.NewRow();
                            //DRow3["Type"] = "Supplier Inspection";
                            //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["GrnNo"].ToString();
                            //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["GrnDate"];
                            //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SupplierCode"].ToString();
                            //DRow3["Flag"] = 0;
                            //DRow3["SINO"] = Convert.ToInt32(i + 1);
                            //DtData3.Rows.Add(DRow3);
                            //DtAllocate3 = DtData3;
                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }

                }
                //LockDt = BL.Autolock("SupInspInsert", DtAllocate3, "");
                //DtData3.Rows.Clear();
                //DtAllocate3.Rows.Clear();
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
                //{
                SW.SWNumeric(Convert.ToString(TxtAccQty.Text), e);
                //}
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
                    GrdCondReason.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                }
            }
            else
            {
                BtnCondQtyReason.Enabled = false;
                GrdCondReason.Rows.Clear();
                DTCondAcptData.Rows.Clear();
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
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)), 2).ToString();
                            TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)), 2).ToString();
                        }
                        else
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                            TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                        }
                    }

                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtCondAcptQty.Text))
                    {
                        DeviationSum = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text);

                        if (Convert.ToDouble(TxtAccQty.Text) > DeviationSum)
                        {
                            MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty : Balance Issue Qty is - '" + DeviationSum + "'", SW.strCompanyName);
                            TxtAccQty.Text = Math.Round(DeviationSum, 2).ToString();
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
                            TxtReturnParty.Text = Math.Round(Rework, 2).ToString();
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
                            TxtReworkQty.Text = Math.Round(ReturnParty, 2).ToString();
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
                    TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)), 2).ToString();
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
                    TxtCondAcptQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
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
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)), 2).ToString();
                            TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)), 2).ToString();
                        }
                        else
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                            TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                        }
                    }
                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtAccQty.Text))
                    {
                        AccQty = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text);

                        if (Convert.ToDouble(TxtCondAcptQty.Text) > AccQty)
                        {
                            MessageBox.Show("Deviation Qty Should not Greater Then Issue Qty : Balance Issue Qty is - '" + AccQty + "'", SW.strCompanyName);
                            TxtCondAcptQty.Text = Math.Round(AccQty, 2).ToString();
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
            if (TxtReworkQty.Text != "")
            {
                if (Convert.ToDouble(TxtReworkQty.Text) > 0)
                {
                    BtnRewrk.Enabled = true;
                    TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)), 2).ToString();
                }
                else
                {
                    BtnRewrk.Enabled = false;
                    if (TxtRejQty.Text != "")
                    {
                        TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReworkQty.Text)), 2).ToString();
                    }
                    DTReworkData.Rows.Clear();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReturnParty.Text)), 2).ToString();
                }
                else
                {
                    BtnRejReason.Enabled = false;
                    if (TxtRejQty.Text != "")
                    {
                        TxtReworkQty.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtReturnParty.Text)), 2).ToString();
                    }
                    DtData1.Rows.Clear();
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

        private void TxtInspDate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGrpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                DataTable DTPnd = new DataTable();
                if (chkRetGrn.Checked == true)
                {
                    DTPndGRn1 = BL.GETCUSTINSPDelete("FillPendingRetGrnGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                }
                if (chkRetGrn.Checked == false)
                {
                    DTPndGRn1 = BL.GETCUSTINSPDelete("FillPendingGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                }

                GrdPndGRN.Rows.Clear();

                for (int i = 0; i < DTPndGRn1.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn1.Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn1.Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn1.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn1.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn1.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn1.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn1.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn1.Rows[i]["CustomerPartNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn1.Rows[i]["ReceivedQty"].ToString();
                    GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn1.Rows[i]["QTY"].ToString();

                    if (Check(DTPndGRn1.Rows[i]["GrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn1.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn1.Rows[i]["GrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn1.Rows[i]["GrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                            //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }

                }

            }
            else
            {
                DataTable DTPndGRn = new DataTable();
                DataTable DTPnd = new DataTable();
                if (chkRetGrn.Checked == true)
                {
                    DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGroupItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                }
                else if (chkRetGrn.Checked == false)
                {
                    DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                }

                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                    GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["QTY"].ToString();
                    if (Check(DTPndGRn.Rows[i]["GrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn.Rows[i]["GrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                           // GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }
                }

            }
        }

        private void TxtsItemName_TextChanged(object sender, EventArgs e)
        {
            if (TxtGrpName.Text == "")
            {
                DataTable DTPndGRn1 = new DataTable();
                DataTable DTPnd = new DataTable();
                if (chkRetGrn.Checked == true)
                {
                    //DTPndGRn1 = BL.GETCUSTINSPDelete("FillPendingRetGrnGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                    DTPndGRn1 = BL.GETCUSTINSPDelete("FillPendingItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < DTPndGRn1.Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn1.Rows[i]["CustomerCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn1.Rows[i]["CustomerName"].ToString();
                        GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn1.Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn1.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn1.Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn1.Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn1.Rows[i]["ItemName"].ToString();
                        //GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn1.Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn1.Rows[i]["CustomerPartNo"].ToString();                   
                        GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn1.Rows[i]["ReceivedQty"].ToString();
                        GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn1.Rows[i]["QTY"].ToString();

                        if (Check(DTPndGRn1.Rows[i]["GrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn1.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn1.Rows[i]["GrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn1.Rows[i]["GrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }

                    }
                }
                if (chkRetGrn.Checked == false)
                {
                    //DTPndGRn1 = BL.GETCUSTINSPDelete("FillPendingGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                    DTPndGRn1 = BL.GETCUSTINSPDelete("FillPendingItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < DTPndGRn1.Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn1.Rows[i]["CustomerCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn1.Rows[i]["CustomerName"].ToString();
                        GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn1.Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn1.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn1.Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn1.Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn1.Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn1.Rows[i]["CustomerPartNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn1.Rows[i]["ReceivedQty"].ToString();
                        GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn1.Rows[i]["QTY"].ToString();

                        if (Check(DTPndGRn1.Rows[i]["GrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn1.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn1.Rows[i]["GrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn1.Rows[i]["GrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                               // GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }

                    }
                }

            }
            else
            {
                DataTable DTPndGRn = new DataTable();
                DataTable DTPnd = new DataTable();
                if (chkRetGrn.Checked == true)
                {
                    DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGroupItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");

                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                        GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                        GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["QTY"].ToString();
                        if (Check(DTPndGRn.Rows[i]["GrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                  //  GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn.Rows[i]["GrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                              //  GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }
                    }
                }
                else if (chkRetGrn.Checked == false)
                {

                    DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "", "", "");

                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
                        GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["CustomerPartNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
                        GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["QTY"].ToString();
                        if (Check(DTPndGRn.Rows[i]["GrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    //GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn.Rows[i]["GrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                              //  GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }
                    }
                }


            }
            //if (TxtGrpName.Text == "")
            //{
            //    DataTable DTPndGRn = new DataTable();
            //    DataTable DTPnd = new DataTable();
            //    if (chkRetGrn.Checked == true)
            //    {
            //        DTPndGRn = BL.GETCUSTINSPDelete("FillPendingItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
            //    }
            //    else if (chkRetGrn.Checked == false)
            //    {
            //        DTPndGRn = BL.GETCUSTINSPDelete("FillPendingItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
            //    }
            //    GrdPndGRN.Rows.Clear();
            //    TxtGrpName.Text = "";
            //    for (int i = 0; i < DTPndGRn.Rows.Count; i++)
            //    {
            //        GrdPndGRN.Rows.Add();
            //        GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
            //        GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
            //        GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
            //        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
            //        GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
            //        GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
            //        GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
            //        GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
            //        GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["QTY"].ToString();
            //    }


                    //if (Check(DTPndGRn.Rows[i]["GrnNo"].ToString()) == false)
                    //{
                    //    DataTable dt1 = new DataTable();
                    //    DataTable FlagDt = new DataTable();
                    //    dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
                    //    string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
                    //    if (flag == "1")
                    //    {
                    //        string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString());
                    //        DateTime RevDate = Convert.ToDateTime(RevisionDate);
                    //        if (RepeatedCheck(RevDate) == true)
                    //        {
                    //            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                    //        }
                    //        else
                    //        {
                    //            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                    //            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                    //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                    //            dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn.Rows[i]["GrnNo"].ToString(), "");

                    //        }

                    //    }

                    //    else
                    //    {

                    //        GrdPndGRN.Rows[i].Cells[10].Value = "False";
                    //        GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                    //        GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


                    //    }
                    //}


                    //else
                    //{
                    //    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    //}

            //    }

            //}
            //else
            //{
            //    DataTable DTPndGRn = new DataTable();
            //    DataTable DTPnd = new DataTable();
            //    if (chkRetGrn.Checked == true)
            //    {
            //        DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGroupItemRetGrn", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
            //    }
            //    if (chkRetGrn.Checked == false)
            //    {
            //        DTPndGRn = BL.GETCUSTINSPDelete("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
            //    }

            //    GrdPndGRN.Rows.Clear();
            //    for (int i = 0; i < DTPndGRn.Rows.Count; i++)
            //    {
            //        GrdPndGRN.Rows.Add();
            //        GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["CustomerCode"].ToString();
            //        GrdPndGRN.Rows[i].Cells[1].Value = DTPndGRn.Rows[i]["CustomerName"].ToString();
            //        GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["GrnNo"].ToString();
            //        GrdPndGRN.Rows[i].Cells[3].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
            //        GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["SubGroup"].ToString();
            //        GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["ItemCode"].ToString();
            //        GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["ItemName"].ToString();
            //        GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["ReceivedQty"].ToString();
            //        GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["QTY"].ToString();
            //        if (Check(DTPndGRn.Rows[i]["GrnNo"].ToString()) == false)
            //        {
            //            DataTable dt1 = new DataTable();
            //            DataTable FlagDt = new DataTable();
            //            dt1 = BL.Autolock("SelectCustinsp", DTPnd, "", "");
            //            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString(), "Type", "Customer Inspection");
            //            if (flag == "1")
            //            {
            //                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["GrnNo"].ToString());
            //                DateTime RevDate = Convert.ToDateTime(RevisionDate);
            //                if (RepeatedCheck(RevDate) == true)
            //                {
            //                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
            //                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
            //                }
            //                else
            //                {
            //                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
            //                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
            //                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
            //                    dt1 = BL.Autolock("UpdateCustinsp", DTPnd, DTPndGRn.Rows[i]["GrnNo"].ToString(), "");

            //                }

            //            }

            //            else
            //            {

            //                GrdPndGRN.Rows[i].Cells[10].Value = "False";
            //                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
            //                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;


            //            }
            //        }


            //        else
            //        {
            //            GrdPndGRN.Rows[i].Cells[10].Value = "True";
            //        }
            //    }

            //}
        }
        private void SFill()
        {
            try
            {

                DataTable dt = new DataTable();
                dt = BL.GETCUSTINSPDelete("TextChanged", TxtInsp1.Text, "", "", txtGrn1.Text, txtSupplier1.Text, txtItem1.Text, TxtFrom.Text, TxtTo.Text, txtLocation1.Text, MdlAuto.StrAccYear, "", "");
                int rows = dt.Rows.Count;
                if (rows > 0)
                {
                    GrdRecp1.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdRecp1);
                    /*GrdRecp1.Rows.Clear();
                    for (int i = 0; i < rows; i++)
                    {
                        GrdRecp1.Rows.Add();
                        GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                        GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                        GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["CustCode"].ToString();
                        GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "viwAllvendors", "CustomerCode", Convert.ToString(GrdRecp1.Rows[i].Cells[2].Value));
                        GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["GRNNo"].ToString();
                        GrdRecp1.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdRecp1.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdRecp1.Rows[i].Cells[5].Value));
                    }*/
                   
                }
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //            {
            //                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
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

        private void Dtp6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (Dtp6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CUSTINSP");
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

        private void TxtSuppCode_TextChanged(object sender, EventArgs e)
        {

            DataTable dt1 = new DataTable();
            dt1 = BL.GETCUSTINSPDelete("Email", TxtSuppCode.Text, "", "", "", "", "", "", "", "", "", "", "");

            //if (dt1.Rows.Count > 0)
            //{
            //    TxtEmail.Text = dt1.Rows[0]["Email"].ToString();
            //}
        }
        private void LoadReport()
        {
            String com = TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text;
            RptOut = new ReportDocument();
            string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
            String reportPath = String.Format("{0}" + "Reports\\SupplierRejQty.rpt", PathNew);
            RptOut.Load(reportPath);
            ConnectionInfo connectionInfo = new ConnectionInfo();
            connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
            connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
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


            //string ToEmail = TxtEmail.Text;
            string ToEmail = " saravanan.p@mayaappliances.com";
            string FromEmail = "qa@mayaappliances.com";
            RptOut.RecordSelectionFormula = ("({TBL_SUPPINSPHD.InspNo} = '") + com + "')";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.mayaappliances.com");
            string Msg = "Dear" + " " + TxtSuppName.Text + " " + Environment.NewLine + Environment.NewLine + "Kindly find attached Quality control report for the rejections against your supplies." + Environment.NewLine + "Kindly send us your corrective action report for the future supplies.";
            string Msg1 = Environment.NewLine + " Debit note for the rejected Quantity will be sent to you soon." + Environment.NewLine + "Kindly arrange to collect the rejected  material from our stores within 3 days from the date of receipt of this information.";
            string Msg2 = Environment.NewLine + "Otherwise we will send the material to your place on To pay basis.";

            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "QA Team" + Environment.NewLine + "ISMART";

            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "QUALITY INSPECTION REPORT – INWARD";
            mail.Body = Msg + Msg1 + Msg2 + Environment.NewLine + Msg3;
            mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + TxtInspNo.Text + ".pdf"));
            // mail.CC.Add("saravanan.p@mayaappliances.com");
            mail.CC.Add("vamsi.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("qa@mayaappliances.com", "Quality@123");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            // mail.attachment.Dispose();
            MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }


        private bool Holidays(DateTime startDate, DateTime endDate)
        {

            bool flag = true;
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            var testDate = startDate;
            switch (testDate.DayOfWeek)
            {

                case DayOfWeek.Sunday:
                    flag = false;
                    break;

                case DayOfWeek.Saturday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count = dt.Rows.Count;
                    if (count != 0)
                    {
                        flag = false;
                        return false;
                    }
                    dt1 = BL.Autolock("CheckNonworkSat", dt2, Convert.ToString(testDate), "");
                    int count2 = dt1.Rows.Count;
                    if (count2 != 0)
                    {
                        flag = false;
                        return false;
                    }

                    break;
                case DayOfWeek.Friday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count1 = dt.Rows.Count;
                    if (count1 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Thursday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count3 = dt.Rows.Count;
                    if (count3 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Wednesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count4 = dt.Rows.Count;
                    if (count4 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Tuesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count5 = dt.Rows.Count;
                    if (count5 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Monday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count6 = dt.Rows.Count;
                    if (count6 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
            }
            return flag;




        }



        private bool Check(string GrnNo)
        {
            bool Check = true;
            int totaldays = 0, totalhours = 0;
            DateTime GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_CustGrnHd", "GrnNo", GrnNo));
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {
                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {

                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }

                }




            }
            return Check;

        }



        private bool RepeatedCheck(DateTime GrnDate)
        {
            bool Check = true;
            int totaldays = 0, totalhours = 0;
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {

                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {
                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }

                }

            }
            return Check;

        }



        private bool ChkInnerGridRwQty(DataTable DataTab)
        {

            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                if (Convert.ToDouble(TxtReworkQty.Text) > 0)
                {
                    Schqty = Convert.ToDouble(TxtReworkQty.Text);
                    StrFlag = true;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    SchDtQty = 0;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {

                        SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ReworkQTY"].ToString());
                        intr += 1;
                    }
                    if (Schqty != SchDtQty)
                    {
                        MessageBox.Show("Rework Quantity and Rework Reason Inner Quantity Mismatch ", SW.strCompanyName);
                        StrFlag = false;
                        goto End;
                    }
                    SchDtQty = 0;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }




        private bool ChkInnerGridReturntopartyQty(DataTable DataTab)
        {

            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                if (Convert.ToDouble(TxtReturnParty.Text) > 0)
                {
                    Schqty = Convert.ToDouble(TxtReturnParty.Text);
                    StrFlag = true;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    SchDtQty = 0;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {

                        SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["QTY"].ToString());
                        intr += 1;
                    }
                    if (Schqty != SchDtQty)
                    {
                        MessageBox.Show("ReturnTo Party Quantity and ReturnTo Party Reason Inner Quantity Mismatch ", SW.strCompanyName);
                        StrFlag = false;
                        goto End;
                    }
                    SchDtQty = 0;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void TxtInspQty_Enter(object sender, EventArgs e)
        {
            TxtInspQty.SelectAll();
        }

        private void TxtAccQty_Enter(object sender, EventArgs e)
        {
            TxtAccQty.SelectAll();
        }

        private void TxtCondAcptQty_Enter(object sender, EventArgs e)
        {
            TxtCondAcptQty.SelectAll();
        }

        private void TxtRejQty_Enter(object sender, EventArgs e)
        {
            TxtRejQty.SelectAll();
        }

        private void TxtReworkQty_Enter(object sender, EventArgs e)
        {
            TxtReworkQty.SelectAll();
        }

        private void TxtReturnParty_Enter(object sender, EventArgs e)
        {
            TxtReturnParty.SelectAll();
        }

        private void FrmCustInsp_Activated(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }

                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "CustomerInspection", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "CustomerInspection", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmCustInsp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCustInsp_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCustInsp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
                SW.SWCntrlsClear(this);
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
              
                CodeGen();
                SW.SWGridColor(GrdPndGRN);
                SW.SWGridColor(GrdRecInsp);
                SW.SWGridColor(GrdRejReason);
                //SW.SWGridColor(GrdRecp1);
                SW.SWGridColor(GrdAcceptReason);
                SW.SWGridColor(GrdCondReason);
                SW.SWGridColor(GrdReworkReason);
                SW.SWRowHeaderNo(GrdRecInsp);
                SW.SWRowHeaderNo(GrdRejReason);
                //SW.SWRowHeaderNo(GrdRecp1);
                SW.SWRowHeaderNo(GrdPndGRN);
                SW.SWRowHeaderNo(GrdAcceptReason);
                SW.SWRowHeaderNo(GrdCondReason);
                SW.SWRowHeaderNo(GrdReworkReason);

                SW.SWFormButtonStatus(this, "");
                SW.SWRowHeaderNo(GrdGrnSlMain);
                SW.SWGridColor(GrdGrnSlMain);
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW1.DatePickerValidation(DTP1);
                TxtInspBy.Text = MdlAuto.StrUserName;
                digit();
                //FillGrid1();
                chkRetGrn.Enabled = true;

                SW1.AccyearValidation(TxtFrom, TxtTo, Dtp5, Dtp6);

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
                Dt2.Columns.Add("Type", typeof(String));
                Dt2.Columns.Add("slno", typeof(int));
                Dt2.Columns.Add("Method", typeof(String));
                Dt2.Columns.Add("min", typeof(String));
                Dt2.Columns.Add("max", typeof(String));

                DtData1.Columns.Add(new DataColumn("INSPNO", typeof(String)));
                DtData1.Columns.Add(new DataColumn("REASONCODE", typeof(String)));
                DtData1.Columns.Add(new DataColumn("QTY", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SLNO", typeof(int)));

                DTCondAcptData.Columns.Add(new DataColumn("CondAcptINSPNO", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptREASONCODE", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptQTY", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptSLNO", typeof(int)));

                DTReworkData.Columns.Add(new DataColumn("ReworkINSPNO", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkREASONCODE", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkQTY", typeof(String)));
                DTReworkData.Columns.Add(new DataColumn("ReworkSLNO", typeof(int)));

                DtData3.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TransactionDate", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Flag", typeof(int)));
                DtData3.Columns.Add(new DataColumn("EntryDate", typeof(DateTime)));
                DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtData4.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TransactionDate", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Flag", typeof(int)));
                DtData4.Columns.Add(new DataColumn("EntryDate", typeof(DateTime)));
                DtData4.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtDataLotNo.Columns.Add(new DataColumn("InspNo", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("GRNNo", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("LotNo", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("LotQty", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("LotAccQty", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("LotRwQty", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("LotReturnQty", typeof(String)));
                DtDataLotNo.Columns.Add(new DataColumn("SINo", typeof(int)));
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRecInsp_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            SW.CopyAndPasteErrorHandle("", GrdRecInsp, e);
        }

        private void GrdRecp1_Sorted(object sender, EventArgs e)
        {
            //SW.SWRowHeaderNo(GrdRecp1);
        }

        private void button2_Click(object sender, EventArgs e)
        {
            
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

        private void BtnDrawUpload_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = true;
            PnlUpload.BringToFront();
        }

        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert1.Text));
                }
            }
        }

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert1.Text) != "")
                {
                    //System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert1.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert1.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                    }
                }
            }
        }

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert2.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert2.Text));
                }
            }
        }

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert2.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert2.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert2.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
                    }
                }
            }
        }

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert3.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert3.Text));
                }
            }
        }

        private void BtnPreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert3.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert3.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert3.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
                    }
                }
            }
        }

        private void BtnBrowse4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert4.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert4.Text));
                }
            }
        }

        private void BtnPreview4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert4.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert4.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert4.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert4.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert4.Text));
                    }
                }
            }
        }

        private void BtnBrowse5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert5.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert5.Text));
                }
            }
        }

        private void BtnPreview5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert5.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert5.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert5.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert5.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert5.Text));
                    }
                }
            }
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                               {
                                   if (Convert.ToString(filepath) != "")
                                   {
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item;
                                       fileName = fileName.Replace("/", "-");
                                       string sourcePath = filepath;
                                       string targetPath = MdlAuto.IMAGEPATH;
                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;
                                       string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       if (File == fileName + "." + sps.Last())
                                       {
                                           try
                                           {
                                               System.IO.File.Delete(ExsitFile);
                                           }
                                           catch (IOException iox)
                                           {
                                               Console.WriteLine(iox.Message);
                                           }
                                       }
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                               else
                               {
                                   if (Convert.ToString(filepath) != "")
                                   {
                                       //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item;

                                       string sourcePath = filepath;
                                       string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CusInspection";

                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;

                                       string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CusInspection\\" + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       if (File == fileName + "." + sps.Last())
                                       {
                                           try
                                           {
                                               System.IO.File.Delete(ExsitFile);
                                           }
                                           catch (IOException iox)
                                           {
                                               Console.WriteLine(iox.Message);
                                           }
                                       }
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                           }
                           else
                           {
                               if (Convert.ToString(filepath) != "")
                               {
                                   //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                                   string sp = filepath;
                                   string[] sps;
                                   sps = sp.Split(".".ToCharArray());
                                   string fileName = Item;

                                   string sourcePath = filepath;
                                   string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CusInspection";

                                   string sourceFile = System.IO.Path.Combine(sourcePath);
                                   UplodeFile = System.IO.Path.Combine(sourcePath);
                                   string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                   if (!System.IO.Directory.Exists(targetPath))
                                   {
                                       System.IO.Directory.CreateDirectory(targetPath);
                                   }
                                   UplodeFile = destFile;

                                   string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\CusInspection\\" + fileName + "." + sps.Last();
                                   string File = Path.GetFileName(ExsitFile);

                                   if (File == fileName + "." + sps.Last())
                                   {
                                       try
                                       {
                                           System.IO.File.Delete(ExsitFile);
                                       }
                                       catch (IOException iox)
                                       {
                                           Console.WriteLine(iox.Message);
                                       }
                                   }
                                   System.IO.File.Copy(sourceFile, destFile, true);
                               }
                           }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtCert1.Text != "")
            {
                String Path = Convert.ToString(TxtCert1.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-1");
                FileCopy(Path, item);
                TxtCert1.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert2.Text != "")
            {
                String Path = Convert.ToString(TxtCert2.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-2");
                FileCopy(Path, item);
                TxtCert2.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert3.Text != "")
            {
                String Path = Convert.ToString(TxtCert3.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-3");
                FileCopy(Path, item);
                TxtCert3.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert4.Text != "")
            {
                String Path = Convert.ToString(TxtCert4.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-4");
                FileCopy(Path, item);
                TxtCert4.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert5.Text != "")
            {
                String Path = Convert.ToString(TxtCert5.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-5");
                FileCopy(Path, item);
                TxtCert5.Text = Convert.ToString(UplodeFile);
            }
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PnlUpload.Visible = false;
        }

        private void BtnUpCancel_Click(object sender, EventArgs e)
        {

            PnlUpload.Visible = false;
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {
            if (TxtItemCode.Text != "")
            {
                BtnDrawUpload.Enabled = true;
            }
            else
            {
                BtnDrawUpload.Enabled = false;
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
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

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdRecp1.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid1();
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

            FillGrid1();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();

        }

        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.GETCUSTINSPDelete("Fill", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void GrdRecp1_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedrow = GrdRecp1.Row;
                if (GrdRecp1.MouseRow > 0)
                {
                    if (Convert.ToString(GrdRecp1[selectedrow, 1]) != "" || Convert.ToString(GrdRecp1[selectedrow, 1]) != null)
                    {
                        if (GrdRecp1.ColSel == 8)
                        {
                            SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";

                            string sp = Convert.ToString(GrdRecp1[selectedrow, 1]);
                            string[] no = sp.Split('/');
                            TxtInspNo.Text = no[0].Substring(no[0].Length - 5, 5);
                            TxtAccYear.Text = no[1];
                            TxtInspDate.Text = SW.SWGet_Name("InspDt", "Tbl_CustInspHd", "InspNo", sp);
                            DisplayHeaderTable("SelectHd", sp);
                            DisplayDtTable("SelectDt", sp);
                            DisplayInner("SelectInner", sp);
                            //DisplayInnerSl("SelectInnerSl", sp);
                            DisplayCondAcptInner("SelectCondAsptInner", sp);
                            DisplayReworkInner("SelectReworkInner", sp);
                            digit();
                            tbRecp.SelectedTab = Add;
                            SW.SWFormButtonStatus(this, "Update");
                            TxtLocationCode.Focus();
                        }
                        else if (GrdRecp1.ColSel == 9)
                        {
                            StrAction = "Delete";
                            TxtInspNo.Text = Convert.ToString(GrdRecp1[selectedrow, 1]);

                            SW.SetFunctionalrights("Quality", "Receiving Inspection(Customer)");
                            SW.SWFormButtonStatus(this, "Update");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }

                            //if (StrAction == "Delete")
                            //{
                            //    MessageBox.Show("Delete not allow", SW.strCompanyName);
                            //    return;
                            //}

                            //if (SW.ChkReverseData("Inspection No", "Tbl_StoreInwardDt","InspectionNo", Convert.ToString(GrdRecp1.CurrentRow.Cells[0].Value), "", "", "Main Store Inward"))
                            //{

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string sp = Convert.ToString(GrdRecp1[selectedrow, 1]);
                                //DisplayHeaderTable("SelectHd", sp);
                                //DisplayDtTable("SelectDt", sp);
                                //DisplayInner("SelectInner", sp);
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.GETCUSTINSPDelete("Delete", Convert.ToString(GrdRecp1[selectedrow, 1]), "", "", "", "", "", "", "", "", "", "", "");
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
                                chkRetGrn.Checked = false;
                                TxtInspBy.Text = MdlAuto.StrUserName;
                                FillGrid();
                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                CodeGen();
                            }

                            //}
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

        private void BtnLotNoOk_Click(object sender, EventArgs e)
        {
            double totalrew = 0.00;
            double totalRetParty = 0.00;
            double totalAccepted = 0.00;

            DtDataLotNo.Rows.Clear();
            for (int i = 0; i < GrdLotNo.Rows.Count - 1; i++)
            {
                if ((Convert.ToDouble(GrdLotNo.Rows[i].Cells[1].Value)) < (Convert.ToDouble(GrdLotNo.Rows[i].Cells[2].Value) + Convert.ToDouble(GrdLotNo.Rows[i].Cells[3].Value) + Convert.ToDouble(GrdLotNo.Rows[i].Cells[4].Value)))
                {
                    MessageBox.Show("LotNo Qty Mismatch");
                    return;
                }

                totalrew = totalrew + Convert.ToDouble(GrdLotNo.Rows[i].Cells[3].Value);
                totalRetParty = totalRetParty + Convert.ToDouble(GrdLotNo.Rows[i].Cells[4].Value);
                totalAccepted = totalAccepted + Convert.ToDouble(GrdLotNo.Rows[i].Cells[2].Value);

            }
            DataTable_Read2();
            if (Convert.ToDouble(TxtLotNoAccepedQty.Text) != totalAccepted || Convert.ToDouble(TxtRewLotNo.Text) != totalrew)
            {
                MessageBox.Show("Either Rework Qty or Return Qty mismatch");
                PnlLotNo.Visible = true;
                GrdLotNo.Visible = true;
                PnlLotNo.BringToFront();
                button2.SendToBack();
                return;
            }
            else
            {
                PnlLotNo.Visible = false;
                GrdLotNo.Visible = false;
                PnlLotNo.BringToFront();
                button2.SendToBack();
                return;
            }
        }

        private void BtnLoNoCancel_Click(object sender, EventArgs e)
        {
            //PnlLotNo.Visible = false;
            //GrdLotNo.Visible = false;
            //// GrdBinNo.Rows.Clear();
            //PnlLotNo.SendToBack();
            //BtnLotNoRequired.BringToFront();
        }

        private void GrdLotNo_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdLotNo_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void BtnLoNoCancel_Click_1(object sender, EventArgs e)
        {
            PnlLotNo.Visible = false;
            GrdLotNo.Visible = false;
            // GrdBinNo.Rows.Clear();
            PnlLotNo.SendToBack();
            button2.BringToFront();
        }

        private void button2_Click_1(object sender, EventArgs e)
        {
            if (chkRetGrn.Checked == false)
            {
                if (TxtGrnNo.Text != "")
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                    if (a == "Yes")
                    {
                        //if (TxtBillNo.Text == "")
                        //{
                        //    MessageBox.Show("BinNo Should Be Must", SW.strCompanyName);
                        //    return;
                        //}

                        button2.Enabled = true;
                        PnlLotNo.Visible = true;
                        GrdLotNo.Visible = true;
                        SW.SWRowHeaderNo(GrdLotNo);
                        PnlLotNo.BringToFront();
                        button2.SendToBack();
                        String com = TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text;
                        TxtInspLotNo.Text = com;
                        TxtGRNLotNo.Text = TxtGrnNo.Text;
                        TxtLotItemCode.Text = TxtItemCode.Text;
                        TxtLotNoAccepedQty.Text = TxtAccQty.Text;
                        TxtRewLotNo.Text = TxtReworkQty.Text;
                        TxtRetLotNo.Text = TxtReturnParty.Text;
                        GrdLotNo.Columns[3].Visible = true;
                        if (BtnSubmit.Text == "&Submit")
                        {
                            try
                            {
                                if (DtDataLotNo.Rows.Count <= 0)
                                {

                                    DataTable dt = new DataTable();
                                    dt = BL.GETCUSTINSPDelete("SelectlotNo", "", "", TxtLotItemCode.Text, TxtGRNLotNo.Text, "", "", "", "",TxtLocationCode.Text,MdlAuto.StrAccYear,"","");
                                    int rows = dt.Rows.Count;
                                    GrdLotNo.Rows.Clear();
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < rows; i++)
                                        {
                                            GrdLotNo.Rows.Add();
                                            //GrdLotNo.Rows[i].Cells[0].Value = dt.Rows[i]["BarCode"].ToString();
                                            GrdLotNo.Rows[i].Cells[0].Value = dt.Rows[i]["LotNo"].ToString();
                                            GrdLotNo.Rows[i].Cells[1].Value = dt.Rows[i]["Qty"].ToString();
                                        }
                                        SW.SWRowHeaderNo(GrdLotNo);
                                    }
                                }
                            }
                            catch (Exception ex)
                            {
                                MessageBox.Show(ex.Message.ToString());
                            }
                        }
                    }
                    else
                    {
                        button2.Enabled = false;
                    }
                    if (DTBinNoData.Rows.Count >= 1)
                    {
                        FillInnerGridBinNo(DTBinNoData, "DTBinNoData");
                    }
                }
            }
        }


        private void FillInnerGridBinNo(DataTable DataTab, String st)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtAccQty.Text))
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DTBinNoData")
                    {
                        GrdLotNo.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        String com = TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DTBinNoData.Rows[inti]["InspNo"].ToString() == com && (DTBinNoData.Rows[inti]["GrnNo"].ToString() == TxtGrnNo.Text) && (DTBinNoData.Rows[inti]["ItemCode"].ToString() == TxtItemCode.Text)))
                            {
                                GrdLotNo.Rows.Add();
                                GrdLotNo.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["LotNo"].ToString();
                                GrdLotNo.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["LotQty"].ToString();
                                GrdLotNo.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["LotAccQty"].ToString();
                                GrdLotNo.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["LotRwQty"].ToString();
                                GrdLotNo.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["LotReturnQty"].ToString();
                                // GrdBinNo.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["LotReturnQty"].ToString();
                                intr += 1;
                            }
                            double totalrew = 0.00;
                            double totalRetParty = 0.00;
                            double totalAccepted = 0.00;

                            for (int i = 0; i < GrdLotNo.Rows.Count; i++)
                            {

                                totalrew = totalrew + Convert.ToDouble(GrdLotNo.Rows[i].Cells[3].Value);
                                totalRetParty = totalRetParty + Convert.ToDouble(GrdLotNo.Rows[i].Cells[4].Value);
                                totalAccepted = totalAccepted + Convert.ToDouble(GrdLotNo.Rows[i].Cells[2].Value);

                            }
                            TxtRewTotalLotNo.Text = Convert.ToString(totalrew);
                            TxtRetTotalLotNo.Text = Convert.ToString(totalRetParty);
                            TxtTotalLotAccQty.Text = Convert.ToString(totalAccepted);
                        }
                        SW.SWRowHeaderNo(GrdLotNo);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLotNo_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            double totalrew = 0.00;
            double totalRetParty = 0.00;
            double totalAccepted = 0.00;
            for (int i = 0; i < GrdLotNo.Rows.Count; i++)
            {


                totalrew = totalrew + Convert.ToDouble(GrdLotNo.Rows[i].Cells[3].Value);
                totalRetParty = totalRetParty + Convert.ToDouble(GrdLotNo.Rows[i].Cells[4].Value);
                totalAccepted = totalAccepted + Convert.ToDouble(GrdLotNo.Rows[i].Cells[2].Value);
            }
            TxtRewTotalLotNo.Text = Convert.ToString(totalrew);
            TxtRetTotalLotNo.Text = Convert.ToString(totalRetParty);
            TxtTotalLotAccQty.Text = Convert.ToString(totalAccepted);


        }

        private void GrdLotNo_CellEndEdit_1(object sender, DataGridViewCellEventArgs e)
        {
            double totalrew = 0.00;
            double totalRetParty = 0.00;
            double totalAccepted = 0.00;
            for (int i = 0; i < GrdLotNo.Rows.Count; i++)
            {


                totalrew = totalrew + Convert.ToDouble(GrdLotNo.Rows[i].Cells[3].Value);
                totalRetParty = totalRetParty + Convert.ToDouble(GrdLotNo.Rows[i].Cells[4].Value);
                totalAccepted = totalAccepted + Convert.ToDouble(GrdLotNo.Rows[i].Cells[2].Value);
            }
            TxtRewTotalLotNo.Text = Convert.ToString(totalrew);
            TxtRetTotalLotNo.Text = Convert.ToString(totalRetParty);
            TxtTotalLotAccQty.Text = Convert.ToString(totalAccepted);

        }


        public void DataTable_Read2()
        {
            try
            {
                InnerDataDel2(DtDataLotNo);
                for (int i = 0; i < GrdLotNo.Rows.Count - 1; i++)
                {
                    DRowLotNo = DtDataLotNo.NewRow();
                    DRowLotNo["InspNo"] = TxtInspLotNo.Text;
                    DRowLotNo["GRNNo"] = TxtGRNLotNo.Text;
                    DRowLotNo["ItemCode"] = TxtLotItemCode.Text;
                    DRowLotNo["LotNo"] = Convert.ToString(GrdLotNo.Rows[i].Cells[0].Value);
                    DRowLotNo["LotQty"] = Convert.ToString(GrdLotNo.Rows[i].Cells[1].Value);
                    DRowLotNo["LotAccQty"] = Convert.ToString(GrdLotNo.Rows[i].Cells[2].Value);
                    DRowLotNo["LotRwQty"] = Convert.ToString(GrdLotNo.Rows[i].Cells[3].Value);
                    DRowLotNo["LotReturnQty"] = Convert.ToString(GrdLotNo.Rows[i].Cells[4].Value);
                    DRowLotNo["SINo"] = Convert.ToInt32(i + 1);
                    DtDataLotNo.Rows.Add(DRowLotNo);
                    DtAllocateLotNo = DtDataLotNo;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void InnerDataDel2(DataTable DT1)
        {
            try
            {
                string VntProdNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtDataLotNo.Rows[j - 1]["InspNo"].ToString() == VntProdNo && DtDataLotNo.Rows[j - 1]["GrnNo"].ToString() == TxtGRNLotNo.Text))
                        //if ((DtData7.Rows[j - 1]["GrnNo"].ToString() == InvNo.ToString()))
                        {
                            DtDataLotNo.Rows.Remove(DtDataLotNo.Rows[j - 1]);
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
    }
}