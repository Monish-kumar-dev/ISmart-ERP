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
using C1.Win.C1FlexGrid;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmInpInsp : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intInc_No;
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();

        DataSet ds1 = new DataSet();
        DataSet ds = new DataSet();
        DataTable Dt1 = new DataTable (), Dt2 = new DataTable ();

       
        DataRow DRow1;
        DataRow DRow2;
        DataRow DRow3;
        DataRow DRow4;
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        string Approve = "";
        SaveFileDialog SD = new SaveFileDialog();
        public event DataGridViewDataErrorEventHandler DataError;
        int count = 0;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmInpInsp(string Grnno = "", string Itemcode = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
              DataTable ds = new DataTable();
              if (!String.IsNullOrEmpty(Grnno))
              {
                  Approve = "1";
                  ds = BL.Innerselect("SelectNotification", Grnno, Itemcode, "", "", "", 0, 0,"");
                  int row = ds.Rows.Count;
                  if (row > 0)
                  {
                      TxtLocationCode.Text = ds.Rows[0]["LocationCode"].ToString();
                      TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", TxtLocationCode.Text);
                      TxtProdNo.Text = Grnno;
                      TxtProdDate.Text = ds.Rows[0]["ProductionDate"].ToString();
                      //  TxtMGrnno.Text = FrmView.ListSubVar;
                      TxtPartCode.Text = ds.Rows[0]["PartNo"].ToString();
                      TxtCustPart.Text = ds.Rows[0]["LocationCode"].ToString();
                      TxtPartName.Text = ds.Rows[0]["PartName"].ToString();
                      TxtJobCardNo.Text = ds.Rows[0]["JobCardNo"].ToString();
                      TxtOpeCode.Text = ds.Rows[0]["RetItemCode"].ToString();
                      TxtProdQty.Text = ds.Rows[0]["Qty"].ToString();
                      DataTable dt = new DataTable();
                      dt = BL.Innerselect("SelectInspectionCount", TxtProdNo.Text, "", "", "", "", 0, 0,"");
                      int rownew = dt.Rows.Count;
                      if (rownew > 0)
                      {
                          if (Convert.ToDouble(dt.Rows[0]["Count"]) == 1)
                          {
                              TxtShift.Text = SW.SWGet_Name("Shift", "Tbl_PrdEntHd", "ProductionNo", TxtProdNo.Text);
                          }
                          else
                          {
                              TxtShift.Text = SW.SWGet_Name("Shift", "ShearingProdEntryHd", "EntryNo", TxtProdNo.Text);
                          }
                      }


                      TxtProdDate.Text = SW.SWGet_Name("ProductionDate", "ViwInpInspPnd", "ProductionNo", TxtProdNo.Text);
                      // NEWLY ADDED HEMADEVI kusakabe(12-03-2019)
                      if (CmbType.Text == "Tool Inspection")
                      {
                          TxtProdDate.Text = SW.SWGet_Name("ProductionDate", "ViwToolFlowProcess", "ProductionNo", TxtProdNo.Text);
                      }
                      TxtOpeName.Text = SW.SWGet_Name("RetItemName", "Tbl_PrdEntJob", "RetItemCode", TxtOpeCode.Text);
                      TxtLotNo.Text = SW.SWGet_NameThree("LotNo", "Tbl_PrdEntJob", "ProductionNo", TxtProdNo.Text, "JobCardNo", TxtJobCardNo.Text, "PartNo", TxtPartCode.Text);
                      //TxtProdQty.Text = SW.SWGet_SumQtyThree("Qty", "ViwInpInspPnd", "ProductionNo", FrmView.listvar, "PartNo", FrmView.ListSubVar1, "MGrnno", TxtMGrnno.Text);
                      TxtRejQty.Text = SW.SWGet_NameThree("RejectQty", "Tbl_PrdEntJob", "ProductionNo", TxtProdNo.Text, "JobCardNo", TxtJobCardNo.Text, "PartNo", TxtPartCode.Text);
                      TxtRwQty.Text = SW.SWGet_NameThree("ReworkQty", "Tbl_PrdEntJob", "ProductionNo", TxtProdNo.Text, "JobCardNo", TxtJobCardNo.Text, "PartNo", TxtPartCode.Text);

                      if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
                      if (TxtRwQty.Text == "") TxtRwQty.Text = "0";
                      if (Convert.ToDouble(TxtRejQty.Text) > 0 || Convert.ToDouble(TxtRwQty.Text) > 0)
                      {
                          //TxtAccQty.ReadOnly = true;
                          TxtProdQty.Text = SW.SWGet_NameThree("PrdQty", "Tbl_PrdEntJob", "ProductionNo", TxtProdNo.Text, "JobCardNo", TxtJobCardNo.Text, "PartNo", TxtPartCode.Text);
                          TxtAccQty.Text = SW.SWGet_NameThree("AcceptQty", "Tbl_PrdEntJob", "ProductionNo", TxtProdNo.Text, "JobCardNo", TxtJobCardNo.Text, "PartNo", TxtPartCode.Text);
                          TxtProdQty.ReadOnly = true;
                      }
                      else
                      {
                          TxtAccQty.ReadOnly = false;
                      }

                      GrdInpInsp.Rows.Clear();
                      DisplayPart(TxtProdQty.Text);
                      TxtAccQty.Focus();
                      //DisplayInnerRejProduction("SelectInnerProdRej", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                      //DisplayInnerRwProduction("SelectInnerProdRw", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                      DtData5.Clear();
                      DataTable DT = new DataTable();

                      DT = BL.MGRNselect(TxtJobCardNo.Text, TxtPartCode.Text, TxtProdQty.Text, TxtLocationCode.Text, TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text, TxtProdNo.Text, TxtOpeCode.Text, TxtMGrnno.Text);
                      DtData5 = DT.Copy();

                      int rownew1 = DT.Rows.Count;

                      if (rownew1 > 0)
                      {
                          GrdMGrnno.Rows.Fixed = 1;
                          GrdMGrnno.DataSource = DT;
                          SW.SWRowHeaderNoComp(GrdMGrnno);
                          TxtMGrnno.Text = DT.Rows[0]["GrnNo"].ToString();
                          TxtMItemCode.Text = DT.Rows[0]["Mitemcode"].ToString();
                      }

                  }
              }
        }
      
        private void FrmInpInsp_Load(object sender, EventArgs e)
        {
            try
            {
             ////   GrdInpInsp.CellFormatting += GrdInpInsp_CellFormatting;

                //if (TxtLocationCode.Text == "")
                //{
                //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                //}
               //// FillGrid();
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdInpInsp);
                SW.SWGridColor(GrdInnCondAc);
                SW.SWGridColor(GrdInnRej);
                SW.SWGridColor(GrdInnRw);
                SW.SWGridColor(GrdRecp1);
                SW.SWRowHeaderNo(GrdInpInsp);
                SW.SWRowHeaderNo(GrdInnCondAc);
                SW.SWRowHeaderNo(GrdInnRej);
                SW.SWRowHeaderNo(GrdInnRw);
                SW.SWRowHeaderNo(GrdRecp1);
                SW.SetFunctionalrights("Quality", "InProcess Inspection");
                SW.SWFormButtonStatus(this, "");

                DtData1.Columns.Add(new DataColumn("InspectionNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ReasonCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ReasonName", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Quantity", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Type", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("OperationCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("OperationName", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TobeProduceTo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("VendorCode", typeof(String)));

                DtData2.Columns.Add(new DataColumn("OperationCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("OperationName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("InspectionNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("ReasonCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("ReasonName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Quantity", typeof(String)));
                DtData2.Columns.Add(new DataColumn("TobeProduceTo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("VendorCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("SINo", typeof(int)));



             
                DtData3.Columns.Add(new DataColumn("InspectionNo", typeof(String)));
                DtData3.Columns.Add(new DataColumn("ReasonCode", typeof(String)));
                DtData3.Columns.Add(new DataColumn("ReasonName", typeof(String)));
                DtData3.Columns.Add(new DataColumn("Quantity", typeof(String)));
                DtData3.Columns.Add(new DataColumn("SINo", typeof(int)));
                TxtInspBy.Text = MdlAuto.StrUserName;
                CmbType.SelectedIndex = 0;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
       
        private void FrmInpInsp_KeyPress(object sender, KeyPressEventArgs e)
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
      
        private void digit()
        {
            if (TxtAccQty.Text == "") TxtAccQty.Text = "0";
            if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
            if (TxtRwQty.Text == "") TxtRwQty.Text = "0";
            if (TxtConAccQty.Text == "") TxtConAccQty.Text = "0";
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
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    _intInc_No = SW.SWGetMaxCode("Tbl_InpInspHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No));
                    TxtInspDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
            }
        }
      
        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataRow DRow = null;
            DtData.Rows.Clear();
            string com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
            DtData.Columns.Add(new DataColumn("InspectionNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Character", typeof(String)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(String)));
            DtData.Columns.Add(new DataColumn("ToleranceMin", typeof(String)));
            DtData.Columns.Add(new DataColumn("ToleranceMax", typeof(String)));
            DtData.Columns.Add(new DataColumn("Classification", typeof(String)));
            DtData.Columns.Add(new DataColumn("MethodOfInsp", typeof(String)));
            DtData.Columns.Add(new DataColumn("P1", typeof(String)));
            DtData.Columns.Add(new DataColumn("P2", typeof(String)));
            DtData.Columns.Add(new DataColumn("P3", typeof(String)));
            DtData.Columns.Add(new DataColumn("P4", typeof(String)));
            DtData.Columns.Add(new DataColumn("P5", typeof(String)));
            DtData.Columns.Add(new DataColumn("P6", typeof(String)));
            DtData.Columns.Add(new DataColumn("P7", typeof(String)));
            DtData.Columns.Add(new DataColumn("P8", typeof(String)));
            DtData.Columns.Add(new DataColumn("P9", typeof(String)));
            DtData.Columns.Add(new DataColumn("P10", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdInpInsp.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["InspectionNo"] = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                DRow["Character"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[0].Value);
                DRow["Specification"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[1].Value);
                DRow["ToleranceMin"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[2].Value);
                DRow["ToleranceMax"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[3].Value);
                DRow["Classification"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[4].Value);
                DRow["MethodOfInsp"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[5].Value);
                DRow["P1"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[6].Value);
                DRow["P2"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[7].Value);
                DRow["P3"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[8].Value);
                DRow["P4"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[9].Value);
                DRow["P5"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[10].Value);
                DRow["P6"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[11].Value);
                DRow["P7"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[12].Value);
                DRow["P8"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[13].Value);
                DRow["P9"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[14].Value);
                DRow["P10"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[15].Value);
                DRow["Remarks"] = Convert.ToString(GrdInpInsp.Rows[i].Cells[16].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData.Copy();
            }
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            DtAllocate3 = DtData3;
            DtAllocate5 = DtData5;

            DtInsert = BL.InpInspEntry(Type, com.ToString(), TxtAccYear.Text,
            TxtInspNo.Text, TxtInspDate.Text, TxtProdNo.Text, TxtProdDate.Text, TxtShift.Text,
            TxtPartCode.Text, TxtPartName.Text, TxtJobCardNo.Text, TxtOpeCode.Text,
            TxtOpeName.Text, TxtProdQty.Text, TxtAccQty.Text, TxtConAccQty.Text, TxtRwQty.Text,
            TxtRejQty.Text, TxtSampQty.Text, TxtInspBy.Text, TxtApproveBy.Text, TxtRemarks.Text,
            SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
            DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3,DtAllocate5, TxtLocationCode.Text,
            TxtCert1.Text, TxtCert2.Text, TxtCert3.Text, TxtCert4.Text, TxtCert5.Text, CmbType.Text, CmbInspType.Text,
            TxtMGrnno.Text, TxtMItemCode.Text, CboDisAssemble.Text, TxtLotNo.Text, TxtOpName.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Quality", "InProcess Inspection");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                TxtInspNo.ReadOnly = true;
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                GrdInnCondAc.Rows.Clear();
                GrdInnRej.Rows.Clear();
                GrdInnRw.Rows.Clear();               
                GrdInpInsp.Rows.Clear();
                SW.SWCntrlsClear(this);

                //if (TxtLocationCode.Text == "")
                //{
                //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                //}
                TxtInspBy.Text = MdlAuto.StrUserName;
               // FillGrid1();
              ////  DTP1.Value = DateTime.Now;
                CmbType.SelectedIndex = 0;
                TxtInspNo.Focus();
            }
            else if (ErrorResult == "No Records")
            {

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
                    case "OPR":
                        SW.SWComSearch("select distinct b.OpCode,c.OperationName from ViwJobCardProdPndNew a,Tbl_FlowProcessDt b,Tbl_Operation c where a.ItemCode=b.ItemCode and b.OpCode=c.OperationCode and a.ItemCode='" + TxtPartCode.Text + "'", "OPR", "b.OpCode", "c.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", " ", "", "  ", "", " ", "", " ", "", " ", "", 0, "");
                        break;
                    case "JobCardNo":
                        //SW.SWComSearch("select a.JobCardNo,b.JobCardDate,a.Qty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.JobCardNo and b.LocationCode='" + TxtLocationCode.Text + "'", "JobCardNo", "a.JobcardNo", "b.JobCardDate", this, "where", "Jobcard No", "JobCard Date", "Desc", "a.Qty", "Qty", "", "  ", "", " ", "", " ", "", " ", "", 0, "");
                        //SW.SWComSearch("select a.JobCardNo,a.JobCardDate,(b.JobCardQty) as Qty,a.ItemCode,a.ItemName from ViwJobCard a,Tbl_JobCard b where a.JobCardNo = b.JobCardNo and   a.LocationCode='" + TxtLocationCode.Text + "' group by a.JobCardNo,a.JobCardDate,b.JobCardQty,a.ItemCode,a.ItemName", "JobCardNo", "a.JobcardNo", "b.JobCardDate", this, "where", "Jobcard No", "JobCard Date", "Desc", "a.Qty", "Qty", "a.ItemCode", "Item Code", "a.ItemName", "Item Name ", "", " ", "", " ", "", 0, "");
                        //break;

                        SW.SWComSearch("select * from (select a.JobCardNo,a.JobCardDate,(b.JobCardQty) as Qty,a.ItemCode,a.ItemName from ViwJobCard a,Tbl_JobCard b where a.JobCardNo = b.JobCardNo and   a.LocationCode='" + TxtLocationCode.Text + "' group by a.JobCardNo,a.JobCardDate,b.JobCardQty,a.ItemCode,a.ItemName ) as a where 1=1", "JobCardNo", "a.JobcardNo", "a.JobCardDate", this, "where", "Jobcard No", "JobCard Date", "Desc", "a.Qty", "Qty", "a.ItemCode", "Item Code", "a.ItemName", "Item Name ", "", " ", "", " ", "", 0, "");
                        break;
                    //case "PARTNO":
                    //    SW.SWComSearch("select distinct a.ItemCode,a.ItemName from ViwJobCardProdPndNew a where 1=1 and a.JobCardNo='"+TxtJobCardNo.Text +"'", "PARTNO", "a.ItemCode", "a.ItemName", this, "where", "Part Code", "Part Name", "Desc", "", " ", "", "  ", "", " ", "", " ", "", " ", "", 0, "");
                    //    break;
                    case "Location":
                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ProdNo":
                        if (CmbType.Text == "Shearing Inspection")
                        {
                            //SW.SWComSearch("select a.ProductionNo,a.MGrnno,a.PartNo,a.PartName,a.RetItemCode,a.Qty from ViwInpInspPndShearing a,Tbl_Location c  where a.LocationCode=c.LocationCode and c.LocationCode='" + TxtLocationCode.Text + "'", "ShearingProdNo", "a.ProductionNo", "a.MGrnno", this, "where", "Production No", "MGrnno", "Desc", "a.PartNo", "Part No", "a.PartName", "Part Name", "a.RetItemCode", "RetItemCode", "a.Qty", "Qty", "", "", "", 0, "");
                            SW.SWComSearch("select a.ProductionNo,a.MGrnno,a.PartNo,a.PartName,a.RetItemCode,a.Qty,a.ProductionDate from ViwInpInspPndShearing a,Tbl_Location c  where a.LocationCode=c.LocationCode and c.LocationCode='" + TxtLocationCode.Text + "'", "ShearingProdNo", "a.ProductionNo", "a.MGrnno", this, "where", "Production No", "MGrnno", "Desc", "a.PartNo", "Part No", "a.PartName", "Part Name", "a.RetItemCode", "RetItemCode", "a.Qty", "Qty", "a.ProductionDate", "Production Date", "", 0, "");

                        }
                        else if (CmbType.Text == "Tool Inspection")
                        {
                            SW.SWComSearch("select a.ProductionNo,a.PartNo,b.CustomerPartno,a.PartName,a.JobCardNo,a.RetItemCode,a.Qty from ViwToolFlowProcess a, Tbl_ItemHd b,Tbl_Location c where a.PartNo=b.itemcode and a.LocationCode=c.LocationCode and c.LocationCode='" + TxtLocationCode.Text + "'", "ProdNo", "ProductionNo", "PartNo", this, "where", "Production No", "Part No", "Desc", "b.CustomerPartNo", "Customer Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "RetItemCode", "Operation Code", "a.Qty", "Qty", "", 0, "");
                        }

                        else if (CmbType.Text == "Rework Inspection")
                        {
                            SW.SWComSearch1("select a.ProductionNo,a.PartNo,b.CustomerPartno,b.ItemName,a.JobCardNo,a.RetItemCode,a.Qty,a.ProductionDate  from ViwInpInspPnd1 a, ViwItemAllDetails b,Tbl_Location c where a.PartNo=b.itemcode and a.LocationCode=c.LocationCode and c.LocationCode='" + TxtLocationCode.Text + "'", "ProdNo", "ProductionNo", "PartNo", this, "where", "Production No", "Part No", "Desc", "b.CustomerPartNo", "Customer Part No", "b.ItemName", "Part Name", "JobCardNo", "JobCard No", "RetItemCode", "Operation Code", "a.Qty", "Qty", "a.ProductionDate", "Production Date", "", 0, "");

                        }
                        else
                        {
                            ////SW.SWComSearch("select a.ProductionNo,a.ProductionDate,a.PartNo,b.CustomerPartno,a.PartName,a.JobCardNo,a.RetItemCode from ViwInpInspPnd a, ViwItemAllDetails b where a.PartNo=b.itemcode", "ProdNo", "ProductionNo", "ProductionDate", this, "where", "Production No", "Production Date", "Desc", "PartNo", "Part No","b.CustomerPartNo","Customer Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "RetItemCode", "Operation Code", "", 0, "");
                            //SW.SWComSearch("select a.ProductionNo,a.PartNo,b.CustomerPartno,b.ItemName,a.JobCardNo,a.RetItemCode,a.Qty from ViwInpInspPnd a, ViwItemAllDetails b,Tbl_Location c where a.PartNo=b.itemcode and a.LocationCode=c.LocationCode and c.LocationCode='" + TxtLocationCode.Text + "'", "ProdNo", "ProductionNo", "PartNo", this, "where", "Production No", "Part No", "Desc", "b.CustomerPartNo", "Customer Part No", "b.ItemName", "Part Name", "JobCardNo", "JobCard No", "RetItemCode", "Operation Code", "a.Qty", "Qty", "", 0, "");
                            ////SW.SWComSearch("select a.ProductionNo,a.ProductionDate,a.PartNo,b.CustomerPartno,a.PartName,a.JobCardNo,a.RetItemCode from ViwInpInspPnd a, ViwItemAllDetails b,Tbl_Location c where a.PartNo=b.itemcode and a.LocationCode=c.LocationCode and c.LocationCode='" + TxtLocationCode.Text + "'", "ProdNo", "ProductionNo", "ProductionDate", this, "where", "Production No", "Production Date", "Desc", "PartNo", "Part No","b.CustomerPartNo","Customer Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "RetItemCode", "Operation Code", "", 0, "");
                            SW.SWComSearch1("select a.ProductionNo,a.PartNo,b.CustomerPartno,b.ItemName,a.JobCardNo,a.RetItemCode,a.Qty,a.ProductionDate  from ViwInpInspPnd a, ViwItemAllDetails b,Tbl_Location c where a.PartNo=b.itemcode and a.LocationCode=c.LocationCode and c.LocationCode='" + TxtLocationCode.Text + "'", "ProdNo", "ProductionNo", "PartNo", this, "where", "Production No", "Part No", "Desc", "b.CustomerPartNo", "Customer Part No", "b.ItemName", "Part Name", "JobCardNo", "JobCard No", "RetItemCode", "Operation Code", "a.Qty", "Qty", "a.ProductionDate", "Production Date", "", 0, "");

                        }
                        break;
                    case "PartNo":
                        String StrSq1 = "select distinct a.Partcode,a.PartName,b.CustomerPartNo from Tbl_InpInspHd a,tbl_itemhd b  where a.partcode=b.itemcode and  a.AccYear='" + MdlAuto.StrAccYear + "' and a.InspectDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                       if (TxtLocationSCode.Text != "")
                        {
                            StrSq1 = StrSq1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationSCode.Text + "'";
                        }
                        if (TxtInsp1.Text != "")
                        {
                            StrSq1 = StrSq1 + "and" + " " + "a.InspectionNo=" + "'" + TxtInsp1.Text + "'";
                        }
                        if (TxtEditJobcard.Text != "")
                        {
                            StrSq1 = StrSq1 + "and" + " " + "a.JobCardNo=" + "'" + TxtEditJobcard.Text + "'";
                        }
                        SW.SWComSearch(StrSq1, "PartNo", "a.Partcode", "a.PartName", this, "where", "Part No", "PartName", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                     
                        break;
                    case "JobcardNoEdit":
                        String StrSq = "select distinct JobCardNo  from Tbl_InpInspHd where AccYear='" + MdlAuto.StrAccYear + "' and InspectDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (TxtLocationSCode.Text != "")
                        {
                            StrSq = StrSq + "and" + " " + "LocationCode=" + "'" + TxtLocationSCode.Text + "'";
                        }
                        if (TxtInsp1.Text != "")
                        {
                            StrSq = StrSq + "and" + " " + "InspectionNo=" + "'" + TxtInsp1.Text + "'";
                        }
                        if (TxtSPartNo.Text != "")
                        {
                            StrSq = StrSq + "and" + " " + "PartCode=" + "'" + TxtSPartNo.Text + "'";
                        }
                        SW.SWComSearch(StrSq, "JobcardNoEdit", "JobCardNo", "", this, "where", "Job CardNo", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Inspect":
                        String StrSq2 = "select distinct a.InspectionNo,a.InspectDate,a.ProdNo,a.ProdDate,a.PartCode,a.PartName,a.JobCardNo from Tbl_InpInspHd a where a.AccYear='" + MdlAuto.StrAccYear + "' and a.InspectDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                      
                        if (TxtLocationSCode.Text != "")
                        {
                            StrSq2 = StrSq2 + "and" + " " + "LocationCode=" + "'" + TxtLocationSCode.Text + "'";
                        }
                        if (TxtSPartNo.Text != "")
                        {
                            StrSq2 = StrSq2 + "and" + " " + "PartCode=" + "'" + TxtSPartNo.Text + "'";
                        }
                        if (TxtEditJobcard.Text != "")
                        {
                            StrSq2 = StrSq2 + "and" + " " + "JobCardNo=" + "'" + TxtEditJobcard.Text + "'";
                        }
                        SW.SWComSearch(StrSq2, "Inspect", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "ProdNo", "Production No", "ProdDate", "Production Date", "PartCode", "Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");
                        //if (TxtLocationSCode .Text != "")
                        //{
                        //    SW.SWComSearch("select distinct a.InspectionNo,a.InspectDate,a.ProdNo,a.ProdDate,a.PartCode,a.PartName,a.JobCardNo from Tbl_InpInspHd a where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'   and a.LocationCode = '" + TxtLocationSCode.Text + "' and InspectDate between   CONVERT(Datetime,'" + TxtFrom.Text + "', 103)  and  CONVERT(Datetime,'" + TxtTo.Text + "', 103)", "Inspect", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "ProdNo", "Production No", "ProdDate", "Production Date", "PartCode", "Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");
                        //}
                        ////SW.SWComSearch("select InspectionNo,InspectDate,ProdNo,ProdDate,PartCode,PartName,JobCardNo from Tbl_InpInspHd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "Inspect", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "ProdNo", "Production No", "ProdDate", "Production Date", "PartCode", "Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");
                        //else if(TxtSPartNo .Text !="")
                        //{
                        //    SW.SWComSearch("select  distinct a.InspectionNo,a.InspectDate,a.ProdNo,a.ProdDate,a.PartCode,a.PartName,a.JobCardNo from Tbl_InpInspHd a where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and a.PartCode = '" + TxtSPartNo.Text + "' and InspectDate between   CONVERT(Datetime,'" + TxtFrom.Text + "', 103)  and  CONVERT(Datetime,'" + TxtTo.Text + "', 103)", "Inspect", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "ProdNo", "Production No", "ProdDate", "Production Date", "PartCode", "Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");
                        //}
                       
                        //else
                        //{
                        //    SW.SWComSearch("select  distinct InspectionNo,InspectDate,ProdNo,ProdDate,PartCode,PartName,JobCardNo from Tbl_InpInspHd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "Inspect", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "ProdNo", "Production No", "ProdDate", "Production Date", "PartCode", "Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");
                        //}
                        //if (TxtLocationSCode.Text != "" && TxtSPartNo.Text != "")
                        //{
                        //    SW.SWComSearch("select distinct a.InspectionNo,a.InspectDate,a.ProdNo,a.ProdDate,a.PartCode,a.PartName,a.JobCardNo from Tbl_InpInspHd a where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and a.PartCode = '" + TxtSPartNo.Text + "' and a.LocationCode = '" + TxtLocationSCode.Text + "'", "Inspect", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "ProdNo", "Production No", "ProdDate", "Production Date", "PartCode", "Part No", "PartName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");
                        //}
                        break;

                    case "Employee":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Approve":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Approve", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                   
                    case "Condition":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "Condition", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Rework":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "Rework", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Reject":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "Reject", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Operation":
                      //  SW.SWComSearch("select Distinct c.operationcode,c.operationname from Tbl_FlowProcessDt as a,(select Distinct *  from Tbl_FlowProcessDt where  RetItemCode ='" + TxtInnRwPartCode.Text + "') as b , tbl_operation as c where c.operationcode=a.opcode and  a.OpNo <= b.opno  and b.itemcode=a.itemcode ", "Operation", "c.OperationCode", "c.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select Distinct c.operationcode,c.operationname from Tbl_FlowProcessDt as a,(select Distinct *  from Tbl_FlowProcessDt where  RetItemCode ='" + TxtOpeCode.Text + "') as b , tbl_operation as c where c.operationcode=a.opcode and  a.OpNo <= b.opno  and b.itemcode=a.itemcode ", "Operation", "c.OperationCode", "c.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
      
                      break;
                        
                    case "MethOfChk":
                        SW.SWComSearch("select InstrumentCode,InstrumentName,Range from Tbl_Instrument union all select GaugeCode,GaugeName,Specification from Tbl_Gauge", "MethOfChk", "InstrumentCode", "InstrumentName", this, "where", "Instrument Code", "Instrument Name", "desc", "Range", "Range", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "VendorCode":
                        SW.SWComSearch("select c.PartyCode,c.PartyName from Tbl_vendorhd c where 1=1", "VendorCode", "c.PartyCode", "c.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "VendorCodeRej":
                        if (Convert.ToString(GrdInnRej.CurrentRow.Cells[3].Value) == "Material Scrap")
                        {
                            SW.SWComSearch("select c.PartyCode,c.PartyName from Tbl_vendorhd c where c.PartyType in ('Supplier' ,'Both')", "VendorCodeRej", "c.PartyCode", "c.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select c.PartyCode,c.PartyName from Tbl_vendorhd c where c.PartyType in ('SubContractor' ,'Both')", "VendorCodeRej", "c.PartyCode", "c.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "OpcodeRej":
                        if (TxtRejQty.Text == "")
                        {
                            SW.SWComSearch("select  b.operationcode,b.OperationName   from tbl_flowprocessdt as a , tbl_operation as b where a.opcode=b.OperationCode and a.ItemCode='" + TxtPartCode.Text + "'", "OpcodeRej", "b.operationcode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select  b.operationcode,b.OperationName   from tbl_flowprocessdt as a , tbl_operation as b where a.opcode=b.OperationCode and a.ItemCode='" + TxtPartCode.Text + "'", "OpcodeRej", "b.operationcode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "SLocation":
                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSqnew = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSqnew, "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "JobCardNo":
                        TxtJobCardNo.Text = FrmView.listvar;
                        TxtProdQty.Text = FrmView.ListSubVar1;
                         TxtPartCode.Text = FrmView.ListSubVar2 ;
                         TxtPartName.Text = FrmView.ListSubVar3;
                         if (CmbType.Text == "Setup Inspection")
                         {
                             setupinspectionsdt();
                            
                             
                         }
                         else if (CmbType.Text != "Insprocess Inspection")
                         {
                             Inprocessinspectionsdt();
                         }
                        break;
                    //case "PARTNO":
                    //    TxtPartCode.Text = FrmView.listvar;
                    //    TxtPartName.Text = FrmView.ListSubVar;
                    //    break;
                    case "OPR":
                        TxtOpeCode.Text = FrmView.listvar;
                        TxtOpeName.Text = FrmView.ListSubVar;
                        break;
                    case "JobcardNoEdit":
                        TxtEditJobcard.Text = FrmView.listvar;
                       // TxtOpeName.Text = FrmView.ListSubVar;
                        break;
                    case "VendorCode":

                        if (SW.SWGridCheckReapted(GrdInnRw, FrmView.listvar, 6))
                        {
                          int  RowCountVen = GrdInnRw.RowCount;
                          GrdInnRw.Rows[RowCountVen - 2].Cells[6].Value = FrmView.listvar;

                        }
                        else
                        {
                            MessageBox.Show("This Vendor Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "VendorCodeRej":

                        if (SW.SWGridCheckReapted(GrdInnRej, FrmView.listvar, 7))
                        {
                            int RowCountVen = GrdInnRej.RowCount;
                            GrdInnRej.Rows[RowCountVen - 2].Cells[7].Value = FrmView.listvar;

                        }
                        else
                        {
                            MessageBox.Show("This Vendor Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "OpcodeRej":

                        string strReasonCode1 = "";
                        if (GrdInnRej.CurrentRow.Cells[0].Value == null)
                        {
                            strReasonCode1 = "";
                        }
                        else
                        {
                            strReasonCode1 = GrdInnRej.CurrentRow.Cells[0].Value.ToString();
                        }


                        if (SW.SWGridCheckReaptedTwo(GrdInnRej, FrmView.listvar, strReasonCode1, 4, 0))
                        {
                            // GrdInnRej.Rows.Add();
                           int  RowCountRej = GrdInnRej.RowCount;
                           GrdInnRej.Rows[RowCountRej - 2].Cells[4].Value = FrmView.listvar;
                           GrdInnRej.Rows[RowCountRej - 2].Cells[5].Value = FrmView.ListSubVar;
                            //GrdInnRej.Rows[RowCount - 2].Cells[2].Selected = true;
                            //GrdInnRej.CurrentCell = GrdInnRej.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Operation Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "ShearingProdNo":
                                 TxtProdNo.Text = FrmView.listvar;
                                 TxtMGrnno.Text = FrmView.ListSubVar;
                                 TxtPartCode.Text = FrmView.ListSubVar1;                                 
                                 TxtPartName.Text = FrmView.ListSubVar2;
                                 TxtOpeCode.Text = FrmView.ListSubVar3;
                                 TxtProdQty.Text = FrmView.ListSubVar4;
                                 TxtProdDate.Text = SW.SWGet_Name("ProductionDate", "ViwInpInspPndShearing", "ProductionNo", FrmView.listvar);
 
                                DataTable dt1 = new DataTable();
                                dt1 = BL.Innerselect("SelectInspectionCount", FrmView.listvar, "", "", "", "", 0, 0,"");
                                int row1 = dt1.Rows.Count;
                                if (row1 > 0)
                                {
                                if (Convert.ToDouble(dt1.Rows[0]["Count"]) == 1)
                                {
                                TxtShift.Text = SW.SWGet_Name("Shift", "Tbl_PrdEntHd", "ProductionNo", FrmView.listvar);
                                }
                                else
                                {
                                TxtShift.Text = SW.SWGet_Name("Shift", "ShearingProdEntryHd", "EntryNo", FrmView.listvar);
                                }
                                } 
                                 if(TxtRejQty.Text=="")  TxtRejQty.Text="0";
                                 if (TxtRwQty.Text == "") TxtRwQty.Text = "0";
                                
                                     TxtAccQty.ReadOnly = false;
                                
                                 GrdInpInsp.Rows.Clear();
                                 DisplayPart(FrmView.ListSubVar1);
                                 TxtAccQty.Focus();
                                 DtData5.Clear();
                                  DataTable DT1 = new DataTable();
                      DT1 = BL.MGRNselect(TxtJobCardNo.Text, TxtPartCode.Text, TxtProdQty.Text, TxtLocationCode.Text, TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text, TxtProdNo.Text, TxtOpeCode.Text, TxtMGrnno.Text);
                      DtData5 = DT1.Copy();

                         int row2 = DT1.Rows.Count;
                         if (row2 > 0)
                         {
                         GrdMGrnno.Rows.Fixed = 1;
                         GrdMGrnno.DataSource = DT1;
                         SW.SWRowHeaderNoComp(GrdMGrnno);
                         TxtMGrnno.Text = DT1.Rows[0]["GrnNo"].ToString();
                         TxtMItemCode.Text = DT1.Rows[0]["Mitemcode"].ToString();    
                         }
                        break;
            
                    case "ProdNo":
                        TxtProdNo.Text = FrmView.listvar;

                      //  TxtMGrnno.Text = FrmView.ListSubVar;
                        TxtPartCode.Text = FrmView.ListSubVar;
                        TxtCustPart.Text = FrmView.ListSubVar1;
                        TxtPartName.Text = FrmView.ListSubVar2;
                        TxtJobCardNo.Text = FrmView.ListSubVar3;
                        TxtOpeCode.Text = FrmView.ListSubVar4;
                        TxtProdQty.Text = FrmView.ListSubVar5;

                       string input = FrmView.ListSubVar4;
                      // string result = input.Split(new[] { "-AA-" }, StringSplitOptions.None)[1];

                       string result = SW.SWGet_Name("OpCode", "tbl_flowprocessdt", "RetItemCode", input);
                       TxtOpName.Text = SW.SWGet_Name("OperationName", "tbl_operation", "operationcode", result);

                        DataTable dt = new DataTable();
                        dt = BL.Innerselect("SelectInspectionCount", FrmView.listvar, "", "", "", "", 0, 0,"");
                        int row = dt.Rows.Count;
                        if (row > 0)
                        {
                            if (Convert.ToDouble(dt.Rows[0]["Count"]) == 1)
                            {
                                TxtShift.Text = SW.SWGet_Name("Shift", "Tbl_PrdEntHd", "ProductionNo", FrmView.listvar);
                            }
                            else
                            {
                                TxtShift.Text = SW.SWGet_Name("Shift", "ShearingProdEntryHd", "EntryNo", FrmView.listvar);
                            }
                        }


                        TxtProdDate.Text = SW.SWGet_Name("ProductionDate", "ViwInpInspPnd", "ProductionNo", FrmView.listvar);
                        // NEWLY ADDED HEMADEVI kusakabe(12-03-2019)
                        if (CmbType.Text == "Tool Inspection")
                        {
                            TxtProdDate.Text = SW.SWGet_Name("ProductionDate", "ViwToolFlowProcess", "ProductionNo", FrmView.listvar);
                        }
                        TxtOpeName.Text = SW.SWGet_Name("RetItemName", "Tbl_PrdEntJob", "RetItemCode", FrmView.ListSubVar4);
                        TxtLotNo.Text = SW.SWGet_NameThree("LotNo", "Tbl_PrdEntJob", "ProductionNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar3, "PartNo", FrmView.ListSubVar);
                        //TxtProdQty.Text = SW.SWGet_SumQtyThree("Qty", "ViwInpInspPnd", "ProductionNo", FrmView.listvar, "PartNo", FrmView.ListSubVar1, "MGrnno", TxtMGrnno.Text);
                        TxtRejQty.Text = SW.SWGet_NameThree("RejectQty", "Tbl_PrdEntJob", "ProductionNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar3, "PartNo", FrmView.ListSubVar);
                        TxtRwQty.Text = SW.SWGet_NameThree("ReworkQty", "Tbl_PrdEntJob", "ProductionNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar3, "PartNo", FrmView.ListSubVar);

                        if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
                        if (TxtRwQty.Text == "") TxtRwQty.Text = "0";
                        if (Convert.ToDouble(TxtRejQty.Text) > 0 || Convert.ToDouble(TxtRwQty.Text) > 0)
                        {
                            //TxtAccQty.ReadOnly = true;
                            TxtProdQty.Text = SW.SWGet_NameThree("PrdQty", "Tbl_PrdEntJob", "ProductionNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar3, "PartNo", FrmView.ListSubVar);
                            TxtAccQty.Text = SW.SWGet_NameThree("AcceptQty", "Tbl_PrdEntJob", "ProductionNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar3, "PartNo", FrmView.ListSubVar);
                            TxtProdQty.ReadOnly = true;
                        }
                        else
                        {
                            TxtAccQty.ReadOnly = false;
                        }

                        GrdInpInsp.Rows.Clear();
                        DisplayPart(FrmView.ListSubVar5);
                        TxtAccQty.Focus();
                        DisplayInnerRejProduction("SelectInnerProdRej", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                        DisplayInnerRwProduction("SelectInnerProdRw", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                        DtData5.Clear();
                        DataTable DT = new DataTable();

                        DT = BL.MGRNselect(TxtJobCardNo.Text, TxtPartCode.Text, TxtProdQty.Text, TxtLocationCode.Text, TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text, TxtProdNo.Text, TxtOpeCode.Text, TxtMGrnno.Text);
                        DtData5 = DT.Copy();

                         row1 = DT.Rows.Count;

                        if (row1 > 0)
                        {
                            GrdMGrnno.Rows.Fixed = 1;
                            GrdMGrnno.DataSource = DT;
                            SW.SWRowHeaderNoComp(GrdMGrnno);
                            TxtMGrnno.Text = DT.Rows[0]["GrnNo"].ToString();
                            TxtMItemCode.Text = DT.Rows[0]["Mitemcode"].ToString();
                        }

                       

                        break;

                    case "Inspect":
                        TxtInsp1.Text = FrmView.listvar;
                        break;
                    case "PartNo":
                        TxtSPartNo.Text = FrmView.ListSubVar1;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtInspBy.Text = MdlAuto.StrUserName;
                        break;

                    case "SLocation":
                        TxtLocationSCode .Text = FrmView.listvar;
                        TxtLocationSName.Text = FrmView.ListSubVar;
                        break;

                    case "Condition":
                        int RowCount;
                        if (SW.SWGridCheckReaptedTwo(GrdInnCondAc, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdInnCondAc.Rows.Add();
                            RowCount = GrdInnCondAc.RowCount;
                            GrdInnCondAc.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdInnCondAc.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdInnCondAc.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdInnCondAc.CurrentCell = GrdInnCondAc.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code already Exist", SW.strCompanyName);
                        }
                        break;

                    case "Rework":
                        if (SW.SWGridCheckReaptedTwo(GrdInnRw, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                        {
                        
                            RowCount = GrdInnRw.RowCount;
                            //GrdInnRw.Rows[RowCount - 2].Cells[2].Value = FrmView.listvar;
                            //GrdInnRw.Rows[RowCount - 2].Cells[3].Value = FrmView.ListSubVar;
                            //GrdInnRw.Rows[RowCount - 2].Cells[4].Selected = true;
                            //GrdInnRw.CurrentCell = GrdInnRw.Rows[RowCount - 2].Cells[4];
                            GrdInnRw.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                            GrdInnRw.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                            GrdInnRw.Rows[RowCount - 1].Cells[4].Selected = true;
                            GrdInnRw.CurrentCell = GrdInnRw.Rows[RowCount - 1].Cells[4];

                        }
                        else
                        {
                            MessageBox.Show("Reason Code Already Exists", SW.strCompanyName);
                        }
                        break;


                    case "Operation":

                       if (SW.SWGridCheckReaptedTwo(GrdInnRw, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            //GrdInnRw.Rows.Add();
                            RowCount = GrdInnRw.RowCount;
                            //GrdInnRw.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            //GrdInnRw.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;


                            GrdInnRw.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdInnRw.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;



                            //GrdInnRw.Rows[RowCount - 2].Cells[2].Selected = true;
                            //GrdInnRw.CurrentCell = GrdInnRw.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                        }
                        break;


         

                    case "Reject":
                        if (SW.SWGridCheckReaptedTwo(GrdInnRej, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdInnRej.Rows.Add();
                            RowCount = GrdInnRej.RowCount;
                            GrdInnRej.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdInnRej.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdInnRej.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdInnRej.CurrentCell = GrdInnRej.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "Employee":
                        TxtInspBy.Text = FrmView.ListSubVar;
                        TxtApproveBy.Focus();
                        break;

                    case "Approve":
                        TxtApproveBy.Text = FrmView.ListSubVar;
                        TxtRemarks.Focus();
                        break;
                    case "MethOfChk":
                        GrdInpInsp.CurrentRow.Cells[5].Value = FrmView.listvar + "-" + FrmView.ListSubVar + "-" + FrmView.ListSubVar1;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void DisplayPart(String PartNo)
        {
            try
            {
              
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet ds = new DataSet();
                SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_FlowProcessInner where ItemCode='" + TxtPartCode.Text + "' and RetItemCode='" + TxtOpeCode.Text + "'", con);
                sda.Fill(ds, "Tbl_FlowProcessInner");
                int row = ds.Tables[0].Rows.Count;
                GrdInpInsp.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdInpInsp.Rows.Add();
                    GrdInpInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characters"].ToString();
                    GrdInpInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                    GrdInpInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["TolMinimum"].ToString();
                    GrdInpInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["TolMaximum"].ToString();
                    GrdInpInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
                    GrdInpInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethOfCheck"].ToString();
                   
                    if (MdlAuto.CompanyName == "RJ ENTERPRISES")
                    {
                     
                        sda = new SqlDataAdapter("select * from tbl_dailyproductionpopup where ItemCode='" + TxtPartCode.Text + "' and RetItemCode='" + TxtOpeCode.Text + "'", con);
                        sda.Fill(ds1, "tbl_dailyproductionpopup");

                        GrdInpInsp.Rows[i].Cells[0].Value = ds1.Tables[0].Rows[i]["Character"].ToString();
                        GrdInpInsp.Rows[i].Cells[1].Value = ds1.Tables[0].Rows[i]["Specification"].ToString();
                        GrdInpInsp.Rows[i].Cells[2].Value = ds1.Tables[0].Rows[i]["ToleranceMin"].ToString();
                        GrdInpInsp.Rows[i].Cells[3].Value = ds1.Tables[0].Rows[i]["ToleranceMax"].ToString();
                        GrdInpInsp.Rows[i].Cells[4].Value = ds1.Tables[0].Rows[i]["Classification"].ToString();
                        GrdInpInsp.Rows[i].Cells[5].Value = ds1.Tables[0].Rows[i]["MethodOfInsp"].ToString();
                        GrdInpInsp.Rows[i].Cells[6].Value = ds1.Tables[0].Rows[i]["P1"].ToString();
                        GrdInpInsp.Rows[i].Cells[7].Value = ds1.Tables[0].Rows[i]["P2"].ToString();
                        GrdInpInsp.Rows[i].Cells[8].Value = ds1.Tables[0].Rows[i]["P3"].ToString();
                        GrdInpInsp.Rows[i].Cells[9].Value = ds1.Tables[0].Rows[i]["P4"].ToString();
                        GrdInpInsp.Rows[i].Cells[10].Value = ds1.Tables[0].Rows[i]["P5"].ToString();
                        GrdInpInsp.Rows[i].Cells[11].Value = ds1.Tables[0].Rows[i]["P6"].ToString();
                        GrdInpInsp.Rows[i].Cells[12].Value = ds1.Tables[0].Rows[i]["P7"].ToString();
                        GrdInpInsp.Rows[i].Cells[13].Value = ds1.Tables[0].Rows[i]["P8"].ToString();
                        GrdInpInsp.Rows[i].Cells[14].Value = ds1.Tables[0].Rows[i]["P9"].ToString();
                        GrdInpInsp.Rows[i].Cells[15].Value = ds1.Tables[0].Rows[i]["P10"].ToString();

                        GrdInpInsp.Rows[i].Cells[6].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[7].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[8].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[9].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[10].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[11].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[12].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[13].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[14].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[15].ReadOnly = true;

                    }
                    GrdInpInsp.Rows[i].Cells[0].ReadOnly = true;
                    GrdInpInsp.Rows[i].Cells[1].ReadOnly = true;
                    GrdInpInsp.Rows[i].Cells[2].ReadOnly = true;
                    GrdInpInsp.Rows[i].Cells[3].ReadOnly = true;
                    GrdInpInsp.Rows[i].Cells[4].ReadOnly = true;
                    GrdInpInsp.Rows[i].Cells[5].ReadOnly = true;
                }
                if (row < 1)
                {
                    sda = new SqlDataAdapter("select * from tbl_itemspecification where ItemCode='" + TxtPartCode.Text + "' ", con);
                    sda.Fill(ds, "Tbl_FlowProcessInner");
                    row = ds.Tables[0].Rows.Count;
                    GrdInpInsp.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdInpInsp.Rows.Add();
                        GrdInpInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characterstics"].ToString();
                        GrdInpInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                        GrdInpInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Tolerancemin"].ToString();
                        GrdInpInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["Tolerancemax"].ToString();
                        // GrdInpInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
                        GrdInpInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethodCheck"].ToString();
                        GrdInpInsp.Rows[i].Cells[0].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[1].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[2].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[3].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[4].ReadOnly = true;
                        GrdInpInsp.Rows[i].Cells[5].ReadOnly = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void DisplayHeaderTable(String Type, String InspectionNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.Innerselect("SelectHd", InspectionNo, "", "", "", "", 0, 0,"");
                int row = dt.Rows.Count;
                if (row> 0)
                {
                    CmbType.Text = dt.Rows[0]["Type"].ToString();
                    TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(dt.Rows[0]["InspectDate"]) == "")
                    {
                        TxtInspDate.Text = "";
                    }
                    else
                    {
                        TxtInspDate.Text = Convert.ToDateTime(Convert.ToString(dt.Rows[0]["InspectDate"])).ToString("dd/MM/yyyy");
                    }
                    TxtProdNo.Text = dt.Rows[0]["ProdNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["ProdDate"]) == "")
                    {
                        TxtProdDate.Text = "";
                    }
                    else
                    {
                        TxtProdDate.Text = Convert.ToDateTime(dt.Rows[0]["ProdDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtPartCode.Text = dt.Rows[0]["PartCode"].ToString();
                    TxtCustPart.Text = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", dt.Rows[0]["PartCode"].ToString());
                    TxtPartName.Text = dt.Rows[0]["PartName"].ToString();
                    TxtJobCardNo.Text = dt.Rows[0]["JobCardNo"].ToString();
                    TxtShift.Text = dt.Rows[0]["Shift"].ToString();
                    TxtOpeCode.Text = dt.Rows[0]["OperationCode"].ToString();
                    TxtOpeName.Text = dt.Rows[0]["OperationName"].ToString();
                    TxtProdQty.Text = dt.Rows[0]["ProdQty"].ToString();
                    TxtAccQty.Text = dt.Rows[0]["AccQty"].ToString();
                    TxtConAccQty.Text = dt.Rows[0]["CondAccQty"].ToString();
                    TxtRwQty.Text = dt.Rows[0]["ReworkQty"].ToString();
                    TxtRejQty.Text = dt.Rows[0]["RejQty"].ToString();
                    TxtSampQty.Text = dt.Rows[0]["SampleQty"].ToString();
                    TxtInspBy.Text = dt.Rows[0]["InspectedBy"].ToString();
                    TxtApproveBy.Text = dt.Rows[0]["ApprovedBy"].ToString();
                    TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    TxtMGrnno.Text = dt.Rows[0]["MGrnno"].ToString();
                    TxtMItemCode.Text = dt.Rows[0]["MItemcode"].ToString();
                    TxtLotNo.Text = dt.Rows[0]["LotNo"].ToString();

                    TxtOpName.Text = dt.Rows[0]["OpName"].ToString();

                    //TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    if (dt.Rows[0]["CertNo1"].ToString() == "")
                    {
                        TxtCert1.Text = "";
                    }
                    else
                    {
                        TxtCert1.Text = dt.Rows[0]["CertNo1"].ToString();
                    }
                    if (dt.Rows[0]["CertNo2"].ToString() == "")
                    {
                        TxtCert2.Text = "";
                    }
                    else
                    {
                        TxtCert2.Text = dt.Rows[0]["CertNo2"].ToString();
                    }
                    if (dt.Rows[0]["CertNo3"].ToString() == "")
                    {
                        TxtCert3.Text = "";
                    }
                    else
                    {
                        TxtCert3.Text = dt.Rows[0]["CertNo3"].ToString();
                    }
                    if (dt.Rows[0]["CertNo4"].ToString() == "")
                    {
                        TxtCert4.Text = "";
                    }
                    else
                    {
                        TxtCert4.Text = dt.Rows[0]["CertNo4"].ToString();
                    }
                    if (dt.Rows[0]["CertNo5"].ToString() == "")
                    {
                        TxtCert5.Text = "";
                    }
                    else
                    {
                        TxtCert5.Text = dt.Rows[0]["CertNo5"].ToString();
                    }
                    //CmbType.Text = dt.Rows[0]["Type"].ToString();
                    CmbInspType.Text = dt.Rows[0]["InspType"].ToString();
                    CboDisAssemble.Text = dt.Rows[0]["Disassemble"].ToString();
                
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        public void DisplayDtTable(String Type, String InspectionNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.Innerselect("SelectDt", InspectionNo, "", "", "", "", 0, 0,"");
                GrdInpInsp.Rows.Clear();
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdInpInsp.Rows.Add();
                        GrdInpInsp.Rows[i].Cells[0].Value = dt.Rows[i]["Character"].ToString();
                        GrdInpInsp.Rows[i].Cells[1].Value = dt.Rows[i]["Specification"].ToString();
                        GrdInpInsp.Rows[i].Cells[2].Value = dt.Rows[i]["ToleranceMin"].ToString();
                        GrdInpInsp.Rows[i].Cells[3].Value = dt.Rows[i]["ToleranceMax"].ToString();
                        GrdInpInsp.Rows[i].Cells[4].Value = dt.Rows[i]["Classification"].ToString();
                        GrdInpInsp.Rows[i].Cells[5].Value = dt.Rows[i]["MethodOfInsp"].ToString();
                        GrdInpInsp.Rows[i].Cells[6].Value = dt.Rows[i]["P1"].ToString();
                        GrdInpInsp.Rows[i].Cells[7].Value = dt.Rows[i]["P2"].ToString();
                        GrdInpInsp.Rows[i].Cells[8].Value = dt.Rows[i]["P3"].ToString();
                        GrdInpInsp.Rows[i].Cells[9].Value = dt.Rows[i]["P4"].ToString();
                        GrdInpInsp.Rows[i].Cells[10].Value = dt.Rows[i]["P5"].ToString();
                        GrdInpInsp.Rows[i].Cells[11].Value = dt.Rows[i]["P6"].ToString();
                        GrdInpInsp.Rows[i].Cells[12].Value = dt.Rows[i]["P7"].ToString();
                        GrdInpInsp.Rows[i].Cells[13].Value = dt.Rows[i]["P8"].ToString();
                        GrdInpInsp.Rows[i].Cells[14].Value = dt.Rows[i]["P9"].ToString();
                        GrdInpInsp.Rows[i].Cells[15].Value = dt.Rows[i]["P10"].ToString();
                        GrdInpInsp.Rows[i].Cells[16].Value = dt.Rows[i]["Remarks"].ToString();
                        if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", dt.Rows[i]["Character"].ToString(),
                            "Specification", dt.Rows[i]["Specification"].ToString(), "ItemCode", TxtPartCode.Text) == false)
                        {
                            GrdInpInsp.Rows[i].Cells[0].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[1].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[2].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[3].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[4].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[5].ReadOnly = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        public void DisplayInnerRw(String Type, String InspectNo)
        {
            try
            {
                DtData2 = BL.Innerselect(Type, InspectNo, "", "", "", "", 0, 0,"");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerRwProduction(String Type, String InspectNo)
        {
            try
            {
                DtData2 = BL.Innerselect(Type, InspectNo, TxtProdNo.Text, TxtPartCode.Text, TxtJobCardNo.Text, TxtOpeCode.Text, 0, 0,"");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerRejProduction(String Type, String InspectNo)
        {
            try
            {


                DtData1 = BL.Innerselect(Type, InspectNo, TxtProdNo.Text, TxtPartCode.Text, TxtJobCardNo.Text, TxtOpeCode.Text, 0, 0,"");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    

        public void DisplayInnerRej(String Type, String InspectNo)
        {
                try
                {
                    DtData1 = BL.Innerselect(Type, InspectNo, "", "", "", "", 0, 0,"");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        public void DisplayInnerMRNNO(String Type, String InspectNo)
        {
            try
            {
                DtData5 = BL.Innerselect(Type, InspectNo, "", "", "", "", 0, 0,"");
                GrdMGrnno.Rows.Fixed = 1;
                GrdMGrnno.DataSource = DtData5;
                SW.SWRowHeaderNoComp(GrdMGrnno);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayInnerCA(String Type, String InspectNo)
        {
            try
            {
                DtData3 = BL.Innerselect(Type, InspectNo, "", "", "", "", 0, 0,"");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void QtyChk(String Type, String InspectNo)
        {
            try
            {
                DtData4 = BL.Innerselect("QTY", TxtJobCardNo.Text, "", "", "", "", 0, 0,"");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


      
        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
       
        private void TxtInspDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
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

               // e.Handled = true;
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtProdNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ProdNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtProdNo_Enter(object sender, EventArgs e)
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
        
        private void TxtProdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;

                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ProdNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtProdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    Callsearch("ProdNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtProdNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }
       
        private void TxtProdDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
     
        private void TxtProdDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtProdDate);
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
       
        private void TxtProdDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtProdDate.Text != "")
                {
                    if (TxtProdDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtProdDate.Text);
                        TxtProdDate.Clear();
                        TxtProdDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("Production Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtProdDate.Text), "Inspection Date") == false)
                        {
                            TxtProdDate.Text = "";
                            TxtProdDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
      
        private void TxtPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        
        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "Insprocess Inspection")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void TxtJobSINo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
       
        private void TxtOpeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "Insprocess Inspection")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("OPR");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtOpeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
       
        private void TxtProdQty_KeyPress(object sender, KeyPressEventArgs e)
        {
           
           
        }
      
        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAccQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
      
        private void TxtAccQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtAccQty.Text.ToString() == "")
                {
                    TxtAccQty.Text = "0";
                }
                if (TxtProdQty.Text != "")
                {
                    if (Convert.ToDouble(TxtProdQty.Text) < Convert.ToDouble(TxtAccQty.Text))
                    {
                        MessageBox.Show("Accepted Quantity should not be greater then Production Quantity", SW.strCompanyName);
                        TxtAccQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtAccQty.Focus();
                        return;
                    }
                    else
                    {
                        //Double Rej;
                        //Rej = Convert.ToDouble(TxtProdQty.Text) - Convert.ToDouble(TxtAccQty.Text);
                        //TxtRejQty.Text = Rej.ToString();
                        //TxtRwQty.Text = "0";
                        Double Rej;
                        if (TxtRwQty.Text == "0")
                        {
                            Rej = Convert.ToDouble(TxtProdQty.Text) - Convert.ToDouble(TxtAccQty.Text);
                            TxtRejQty.Text = Rej.ToString();
                        }
                        if (TxtRwQty.Text == "0")
                        {
                            TxtRwQty.Text = "0";
                        }
                    }
                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdInnRej.Rows.Clear();
                }
                if (TxtRwQty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdInnRw.Rows.Clear();
                }
                if (TxtConAccQty.Text == "0")
                {
                    DtData3.Rows.Clear();
                    GrdInnCondAc.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtRejQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtProdQty.Text != "")
                {
                    if (Convert.ToDouble(TxtProdQty.Text) < (Convert.ToDouble(TxtAccQty.Text) + Convert.ToDouble(TxtRejQty.Text)))
                    {
                        MessageBox.Show("Rejection Quantity wrong entry", SW.strCompanyName);
                        TxtRejQty.Text = "0";
                        TxtRwQty.Text = "0";
                        TxtRejQty.Focus();
                        return;
                    }
                    else
                    {
                        Double RW;
                        RW = Convert.ToDouble(TxtProdQty.Text) - (Convert.ToDouble(TxtAccQty.Text) + Convert.ToDouble(TxtRejQty.Text));
                        TxtRwQty.Text = RW.ToString();
                    }
                    if (TxtRejQty.Text == "0")
                    {
                        DtData1.Rows.Clear();
                        GrdInnRej.Rows.Clear();
                    }
                    if (TxtRwQty.Text == "0")
                    {
                        DtData2.Rows.Clear();
                        GrdInnRw.Rows.Clear();
                    }
                    if (TxtConAccQty.Text == "0")
                    {
                        DtData3.Rows.Clear();
                        GrdInnCondAc.Rows.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
        private void TxtRejQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtRejQty.Text != "")
                {
                    if (Convert.ToDouble(TxtRejQty.Text) > 0)
                    {
                        BtnRejReason.Enabled = true;
                    }
                    else
                    {
                        BtnRejReason.Enabled = false;
                        GrdInnRej.Rows.Clear();
                        DtData1.Rows.Clear();
                    }
                }
                else
                {
                    BtnRejReason.Enabled = false;
                    GrdInnRej.Rows.Clear();
                    DtData1.Rows.Clear();
                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdInnRej.Rows.Clear();
                }
                if (TxtRwQty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdInnRw.Rows.Clear();
                }
                if (TxtConAccQty.Text == "0")
                {
                    DtData3.Rows.Clear();
                    GrdInnCondAc.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtRwQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtRwQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
     
        private void TxtRwQty_Leave(object sender, EventArgs e)
        {
            try
            {
                //if (TxtProdQty.Text != "")
                //{
                //    if (Convert.ToDouble(TxtProdQty.Text) < (Convert.ToDouble(TxtAccQty.Text) + Convert.ToDouble(TxtRejQty.Text) + Convert.ToDouble(TxtRwQty.Text)))
                //    {
                //        MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                //        TxtRwQty.Text = "0";
                //        TxtRwQty.Focus();
                //        return;
                //    }
                //}
                if (TxtProdQty.Text != "")
                {
                    if (Convert.ToDouble(TxtProdQty.Text) < (Convert.ToDouble(TxtAccQty.Text) + Convert.ToDouble(TxtRejQty.Text) + Convert.ToDouble(TxtRwQty.Text)))
                    {
                        MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                        if (TxtRwQty.Text == "0")
                        {
                            TxtRwQty.Text = "0";
                        }
                        TxtRwQty.Focus();
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtRwQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtRwQty.Text != "")
                {
                    if (Convert.ToDouble(TxtRwQty.Text) > 0)
                    {
                        BtnRwReason.Enabled = true;
                    }
                    else
                    {
                        BtnRwReason.Enabled = false;
                        GrdInnRw.Rows.Clear();
                        DtData2.Rows.Clear();
                    }
                }
                else
                {
                    BtnRwReason.Enabled = false;
                    GrdInnRw.Rows.Clear();
                    DtData2.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtRwQty_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtRwQty.Text == "")
                //{
                //    TxtRwQty.Text = "0";
                //}
                //else
                //{
                //    if (TxtProdQty.Text != "")
                //    {
                //        Double RwQty;
                //        RwQty = Convert.ToDouble(TxtProdQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRwQty.Text);
                //        TxtRejQty.Text = RwQty.ToString();
                //    }
                //}
                if (TxtRwQty.Text == "")
                {
                    TxtRwQty.Text = "0";
                }
                else
                {
                    if (TxtProdQty.Text != "")
                    {
                        Double RwQty, ConAccQty;
                        RwQty = Convert.ToDouble(TxtProdQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRwQty.Text);
                        ConAccQty = Convert.ToDouble(TxtProdQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRwQty.Text) - Convert.ToDouble(TxtRejQty.Text);
                       // TxtRejQty.Text = RwQty.ToString();
                        if (TxtAccQty.Text == "0" && TxtRwQty.Text == "0" && TxtRejQty.Text == "0")
                        {
                            TxtConAccQty.Text = ConAccQty.ToString();
                        }
                        else 
                        {
                            TxtConAccQty.Text = ConAccQty.ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtConAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtConAccQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
       
        private void TxtConAccQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtConAccQty.Text != "")
                {
                    if (Convert.ToDouble(TxtConAccQty.Text) > 0)
                    {
                        BtnConAcReason.Enabled = true;
                    }
                    else
                    {
                        BtnConAcReason.Enabled = false;
                        GrdInnCondAc.Rows.Clear();
                        DtData3.Rows.Clear();
                    }
                }
                else
                {
                    BtnConAcReason.Enabled = false;
                    GrdInnCondAc.Rows.Clear();
                    DtData3.Rows.Clear();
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
            //    Callsearch("Employee");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
            //    FrmV.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(LblS13, LblHelpApp, 0);
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }
        
        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("Employee");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
            //        FrmV.Show(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    Callsearch("Employee");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
            LblHelpApp.Visible = false;
        }
       
        private void TxtApproveBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Approve");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtApproveBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtApproveBy, LblHelpApp, 1);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
       
        private void TxtApproveBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Approve");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtApproveBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Approve");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtApproveBy_Leave(object sender, EventArgs e)
        {
            LblHelpApp.Visible = false;
        }
       
        private void GrdInnRej_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnRej.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdInnRej.RowCount > 1)
                {
                    LblDelRow1.Visible = true;
                }
                else
                {
                    LblDelRow1.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdInnRej_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnRej.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = false;
                }
                if (GrdInnRej.RowCount > 1)
                {
                    LblDelRow1.Visible = true;
                }
                else
                {
                    LblDelRow1.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdInnRej_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdInnRej, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdInnRej.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Reject");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdInnRej.CurrentCell.ColumnIndex == 4)
                    {
                        if (Convert.ToString(GrdInnRej.CurrentRow.Cells[3].Value) == "Process Scrap")
                        {
                            Callsearch("OpcodeRej");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                    }
                    else if (GrdInnRej.CurrentCell.ColumnIndex == 7)
                    {
                        Callsearch("VendorCodeRej");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                int keyCode1 = (int)Keys.F2;
                if ((int)e.KeyCode == keyCode1)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdInnRej.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdInnRej);
                    InnerDataDelF2Rej(DtData1, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdInnRej.Rows.Insert(GrdInnRej.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdInnRej);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdInnRw_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnRw.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdInnRw.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdInnRw_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnRw.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = false;
                }
                if (GrdInnRw.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void GrdInnRw_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdInnRw, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdInnRw.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    if (GrdInnRw.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Rework");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    if (GrdInnRw.CurrentCell.ColumnIndex == 6)
                    {
                        if (Convert.ToString(GrdInnRw.CurrentRow.Cells[5].Value) == "Subcontractor")
                        {
                            Callsearch("VendorCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdInnRw.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdInnRw);
                    InnerDataDelF2Rw(DtData2, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdInnRw.Rows.Insert(GrdInnRw.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdInnRw);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdInnCondAc_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnCondAc.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp3.Visible = true;
                }
                if (GrdInnCondAc.RowCount > 1)
                {
                    LblDelRow3.Visible = true;
                }
                else
                {
                    LblDelRow3.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
        private void GrdInnCondAc_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnCondAc.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp3.Visible = false;
                }
                if (GrdInnCondAc.RowCount > 1)
                {
                    LblDelRow3.Visible = true;
                }
                else
                {
                    LblDelRow3.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
        private void GrdInnCondAc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdInnCondAc, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdInnCondAc.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Condition");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdInnCondAc.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdInnCondAc);
                    InnerDataDelF2Con(DtData3, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdInnCondAc.Rows.Insert(GrdInnCondAc.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdInnCondAc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdInpInsp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdInpInsp, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdInpInsp);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdInpInsp.Rows.Insert(GrdInpInsp.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdInpInsp.CurrentCell.ColumnIndex == 5)
                    {
                        Callsearch("MethOfChk");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }

                }
                SW.SWRowHeaderNo(GrdInpInsp);
                SW.CopyAndPaste(GrdInpInsp, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void MainVisibleStatus(String Status)
        {
            try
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void BtnRejReason_Click(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (Convert.ToDouble(TxtRejQty.Text) > 0)
                {
                    MainVisibleStatus("Disable");
                    GrdInpInsp.Visible = false;
                    GrpCondReason.Visible = false;
                    gbx1.Visible = false;
                    gbx3.Visible = false;
                    groupBox1.Visible = false;
                    GrpRejReason.Visible = true;
                    GrpRwReason.Visible = false;
                    GrpRejReason.Left = (this.Width / 2) - (GrpRejReason.Width / 2);
                    GrpRejReason.Top = (this.Height / 3) - (GrpRejReason.Height / 3);
                    TxtInnRejQty.Text = TxtRejQty.Text;
                    TxtInnRejInsNo.Text = TxtInspNo.Text;
                    TxtInnRejInsDt.Text = TxtInspDate.Text;
                    TxtInnRejPartCode.Text = TxtPartCode.Text;
                    TxtInnRejPartName.Text = TxtPartName.Text;
                    DTP1.Visible = false;
                    DTP2.Visible = false;
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGridRej(DtData1, "DtData1");
                    }
                    MainVisibleStatus("Disable");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void BtnRwReason_Click(object sender, EventArgs e)
        {
            try
            {
               digit();
               if (Convert.ToDouble(TxtRwQty.Text) > 0)
               {
                   MainVisibleStatus("Disable");
                   GrdInpInsp.Visible = false;
                   GrpCondReason.Visible = false;
                   GrpRejReason.Visible = false;
                   gbx1.Visible = false;
                   gbx3.Visible = false;
                   groupBox1.Visible = false;
                   GrpRwReason.Visible = true;
                   GrpRwReason.Left = (this.Width / 2) - (GrpRwReason.Width / 2);
                   GrpRwReason.Top = (this.Height / 3) - (GrpRwReason.Height / 3);
                   DTP1.Visible = false;
                   DTP2.Visible = false;
                   TxtInnRwQty.Text = TxtRwQty.Text;
                   TxtInnRwInsNo.Text = TxtInspNo.Text;
                   TxtInnRwInsDt.Text = TxtInspDate.Text;
                   TxtInnRwPartCode.Text = TxtPartCode.Text;
                   TxtInnRWPartName.Text = TxtPartName.Text;
                   if (DtData2.Rows.Count >= 1)
                   {
                       FillInnerGridRw(DtData2, "DtData2");
                   }
                   MainVisibleStatus("Disable");
               }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void BtnConAcReason_Click(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (Convert.ToDouble(TxtConAccQty.Text) > 0)
                {
                    MainVisibleStatus("Disable");
                    GrdInpInsp.Visible = false;
                    gbx1.Visible = false;
                    gbx3.Visible = false;
                    groupBox1.Visible = false;
                    GrpCondReason.Visible = true;
                    GrpRejReason.Visible = false;
                    GrpRwReason.Visible = false;
                    TxtInnConAcQty.Text = TxtConAccQty.Text;
                    TxtconAccInsNo.Text = TxtInspNo.Text;
                    TxtConAccInsDt.Text = TxtInspDate.Text;
                    TxtConPartCode.Text = TxtPartCode.Text;
                    TxtConPartName.Text = TxtPartName.Text;
                    GrpCondReason.Left = (this.Width / 2) - (GrpCondReason.Width / 2);
                    GrpCondReason.Top = (this.Height / 3) - (GrpCondReason.Height / 3);
                    DTP1.Visible = false;
                    DTP2.Visible = false;
                    if (DtData3.Rows.Count >= 1)
                    {
                        FillInnerGridCond(DtData3, "DtData3");
                    }
                    MainVisibleStatus("Disable");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtInnRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        
        private void TxtInnRwQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
       
        private void TxtInnConAcQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
       
        private void TxtSampQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSampQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        
        private void FillInnerGridRej(DataTable DataTab, string st)
        {
            try
            {
                if (TxtRejQty.Text != string.Empty)
                {
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdInnRej.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdInnRej.Rows.Add();
                                GrdInnRej.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdInnRej.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdInnRej.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                GrdInnRej.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Type"].ToString();
                                GrdInnRej.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                                GrdInnRej.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["OperationName"].ToString();
                                GrdInnRej.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["TobeProduceTo"].ToString();
                                GrdInnRej.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["VendorCode"].ToString();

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
      
        private void InnerDataDelRej(DataTable DT1)
        {
            try
            {
                String InspectNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {                                               
                        if (DtData1.Rows[j - 1][0].ToString() == InspectNo)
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
        
        private void InnerDataDelF2Rej(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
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
      
        private void FillInnerGridRw(DataTable DataTab, string st)
        {
            try
            {
                if (TxtRwQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdInnRw.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (DtData2.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim())
                            {
                                GrdInnRw.Rows.Add();
                                GrdInnRw.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                                GrdInnRw.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["OperationName"].ToString();
                                GrdInnRw.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdInnRw.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdInnRw.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                GrdInnRw.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TobeProduceTo"].ToString();
                                GrdInnRw.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["VendorCode"].ToString();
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
       
        private void InnerDataDelRw(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == InspectionNo))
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
       
        private void InnerDataDelF2Rw(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntInspNo) && (DtData2.Rows[j - 1][1].ToString() == ReasonCode))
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
       
        private void FillInnerGridCond(DataTable DataTab, string st)
        {
            try
            {
                if (TxtConAccQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData3")
                    {
                        GrdInnCondAc.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData3.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdInnCondAc.Rows.Add();
                                GrdInnCondAc.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdInnCondAc.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdInnCondAc.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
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
        
        private void InnerDataDelCon(DataTable DT1)
        {
            try
            {
                String InspectNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (DtData3.Rows[j - 1][0].ToString() == InspectNo)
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
       
        private void InnerDataDelF2Con(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData3.Rows[j - 1][0].ToString() == VntInspNo) && (DtData3.Rows[j - 1][1].ToString() == ReasonCode))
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

        private bool ChkInnerGridQtyChk(DataTable DataTab, String Msg, Double RecQty)
        {
            Double InnerQty = 0;
            bool StrFlag = true;
            try
            {                
                StrFlag = true;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                InnerQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                    {
                        InnerQty = InnerQty + Convert.ToDouble(DataTab.Rows[inti]["Quantity"].ToString());
                        intr += 1;
                    }

                }
                if (RecQty != InnerQty)
                {
                    MessageBox.Show(Msg + " Quantity and InnerGrid Quantity Mismatch", SW.strCompanyName);
                    StrFlag = false;
                }
            }           
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return StrFlag;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "Insprocess Inspection")
                    {
                        int keyCode = (int)Keys.F1;

                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobSINo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtOpeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "Insprocess Inspection")
                    {
                        int keyCode = (int)Keys.F1;

                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("OPR");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpeName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtProdQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejInsNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejInsNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejInsDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejInsDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejPartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtconAccInsNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtconAccInsNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtConAccInsDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtConAccInsDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtConPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtConPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtConPartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtConPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnConAcQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRwInsNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRwInsNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRwInsDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRwInsDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRwPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRwPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRWPartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRWPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInnRwQty_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtShift_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtShift_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdInnRej_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (StrAction == "New" || StrAction == "ADD" || StrAction == "Edit" || StrAction == "UPDATE" || StrAction == "DELETE")
                //{
                    if (GrdInnRej.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Reject");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdInnRej.CurrentCell.ColumnIndex == 4)
                    {
                        if (Convert.ToString(GrdInnRej.CurrentRow.Cells[3].Value) == "Process Scrap")
                        {
                            Callsearch("OpcodeRej");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                    }
                    else if (GrdInnRej.CurrentCell.ColumnIndex == 7)
                    {
                        Callsearch("VendorCodeRej");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }

               // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInnCondAc_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnCondAc.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Condition");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInnRw_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInnRw.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }

                if (GrdInnRw.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Rework");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }
                if (GrdInnRw.CurrentCell.ColumnIndex == 6)
                {
                    if (Convert.ToString(GrdInnRw.CurrentRow.Cells[5].Value) == "Subcontractor")
                    {
                        Callsearch("VendorCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInpInsp_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GrdInpInsp.CurrentCell.ColumnIndex == 5)
                {
                    Callsearch("MethOfChk");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInpInsp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInpInsp.CurrentCell.ColumnIndex == 5)
                {
                    lblhelp4.Visible = true;
                }
                lblRowIns.Visible = true;

                if (GrdInpInsp.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }

                else
                {
                    LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInpInsp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInpInsp.CurrentCell.ColumnIndex == 5)
                {
                    lblhelp4.Visible = false;
                }
                lblRowIns.Visible = false;
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInpInsp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInpInsp);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInnRej_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInnRej);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInnCondAc_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInnCondAc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInnRw_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInnRw);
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
                if (TxtProdDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Production Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtProdDate.Text), "Inspection Date") == false)
                    {
                        TxtProdDate.Text = "";
                        TxtProdDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmInpInsp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Quality", "InProcess Inspection");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdRecp1.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.Innerselect("Fill", TxtInsp1.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtLocationSCode.Text, 0, 0, TxtSPartNo.Text);

            int row = dt.Rows.Count;
            if (row > 0)
            {
                GrdRecp1.DataSource = dt;
            }
            else
            {
                GrdRecp1.DataSource = dt;
                GrdRecp1.Refresh();
            }
            /*GrdRecp1.Rows.Clear();
            for (int i = 0; i < row; i++)
            {
                GrdRecp1.Rows.Add();
                GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspectionNo"].ToString();
                GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspectDate"]).ToString("dd/MM/yyyy");
                GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["ProdNo"].ToString();
                GrdRecp1.Rows[i].Cells[3].Value = dt.Rows[i]["PartName"].ToString();
                GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
            }*/
        }
        private void FillGrid1()
        {
            DataTable dt = new DataTable();
            dt = BL.Innerselect("FillGrid", TxtInsp1.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtLocationSCode.Text, Convert.ToInt32(CurrentPageIndex.ToString()), Convert.ToInt32(CmbPageSize.Text),"");

            int row = dt.Rows.Count;
            if (row > 0)
            {
                GrdRecp1.DataSource = dt;
            }
            else
            {
                GrdRecp1.DataSource = dt;
                GrdRecp1.Refresh();
            }
           
            //DataTable dt = new DataTable();
            //dt = BL.Innerselect("ShowAll", "", MdlAuto.StrAccYear, "", "", "", 0, 0);
            //int row = dt.Rows.Count;
            //if (row > 0)
            //{
            //    GrdRecp1.DataSource = dt;           
            //}
            /*GrdRecp1.Rows.Clear();
            for (int i = 0; i < row; i++)
            {
                GrdRecp1.Rows.Add();
                GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspectionNo"].ToString();
                GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspectDate"]).ToString("dd/MM/yyyy");
                GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["ProdNo"].ToString();
                GrdRecp1.Rows[i].Cells[3].Value = dt.Rows[i]["PartName"].ToString();
                GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
            }*/
        }

        private void Fillshow()
        {
            DataTable dt = new DataTable();
            dt = BL.Innerselect("ShowAll", TxtInsp1.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtLocationSCode.Text, 0, 0,"");

            int row = dt.Rows.Count;
            if (row > 0)
            {
                GrdRecp1.DataSource = dt;
            }
 
        }



        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_InpInspHd", "InspectionNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }

                CboDisAssemble.Tag = Convert.ToDouble(TxtRejQty.Text) > 0 ? "S DisAssemble " : "";

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdInpInsp))
                    {
                        if (ChkInnerGridQtyChk(DtData2, "Rework", Convert.ToDouble(TxtRwQty.Text)) == false)
                        {
                            return;
                        }
                        if (ChkInnerGridQtyChk(DtData1, "Reject", Convert.ToDouble(TxtRejQty.Text)) == false)
                        {
                            return;
                        }
                        Double OAQTY;
                        OAQTY = 0;
                        OAQTY =Convert.ToDouble(TxtProdQty.Text)-(Convert.ToDouble(TxtRejQty.Text)+Convert.ToDouble(TxtRwQty.Text)+Convert.ToDouble(TxtAccQty.Text));


                        if (OAQTY!=0)
                        {
                            MessageBox.Show("Production Quantity is not tallying with Accepted Qty,ReworkQty,Rejected Qty");
                        }
                            else
                        {
                            
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }    
                        }
                        
                        //button3.Enabled = false;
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
                    SW.SetFunctionalrights("Quality", "InProcess Inspection");
                    SW.SWFormButtonStatus(this, StrAction);                 
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    GrdInnCondAc.Rows.Clear();
                    GrdInnRej.Rows.Clear();
                    GrdInnRw.Rows.Clear();
                    GrdInpInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    //if (TxtLocationCode.Text == "")
                    //{
                    //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    //}
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                  ////  DTP1.Value = DateTime.Now;
                   // FillGrid1();
                    CmbType.SelectedIndex = 0;
                    TxtInspNo.Focus();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecp1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value) != "" || Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value) != null)
                {
                    if (GrdRecp1.CurrentCell.ColumnIndex == 0)
                    {
                        FrmInpInsp_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["locationCode"].Value);
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Convert.ToString(GrdRecp1.CurrentRow.Cells["locationCode"].Value));
                        string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtInspNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        //TxtInspDate.Text = SW.SWGet_Name("InspectDate", "Tbl_InpInspHd", "InspectionNo", sp);
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                        DisplayDtTable("SelectDt", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                        DisplayInnerCA("SelectInnerCA", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                        DisplayInnerRej("SelectInnerRej", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                        DisplayInnerRw("SelectInnerRw", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                        DisplayInnerMRNNO("SelectInnerMGRNNO", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));

                        tbinp.SelectedTab = Add;
                        TxtInspNo.Focus();
                    }
                    else if (GrdRecp1.CurrentCell.ColumnIndex == 1)
                    {
                        StrAction = "Delete";
                        TxtInspNo.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value);
                        SW.SetFunctionalrights("Quality", "InProcess Inspection");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            TxtLocationCode.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["locationCode"].Value);
                            string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value);
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtInspNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                            TxtAccYear.Text = sps[1];

                            DisplayHeaderTable("SelectHd", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                            DisplayDtTable("SelectDt", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                            DisplayInnerCA("SelectInnerCA", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                            DisplayInnerRej("SelectInnerRej", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                            DisplayInnerRw("SelectInnerRw", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspectionNo"].Value));
                            
                            ChangeRecord(StrAction);                                                   
                            
                            DtData1.Rows.Clear();
                            DtData2.Rows.Clear();
                            DtData3.Rows.Clear();
                            GrdInnCondAc.Rows.Clear();
                            GrdInnRej.Rows.Clear();
                            GrdInnRw.Rows.Clear();
                            GrdInpInsp.Rows.Clear();
                            TxtInsp1.Clear();
                            SW.SWCntrlsClear(this);

                            //if (TxtLocationCode.Text == "")
                            //{
                            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            //}
                            FillGrid1();   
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                Fillshow();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void FrmInpInsp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationSCode.Text != "")
                {
                    Callsearch("Inspect");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code is must");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if(TxtLocationSCode .Text !="")
                {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Inspect");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
                 else
                {
                    MessageBox.Show("Location Code is must");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if(TxtLocationSCode .Text !="")
                {
                Callsearch("Inspect");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                FrmV.Show(this);
                e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code is must");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtInspNo.Text != "" && StrAction == "New")
                {
                    if (SW.ChkRepeatData("Tbl_InpInspHd", "InspectionNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtInspNo.Text = "";
                        TxtInspNo.Focus();
                    }
                }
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
            //        dt = BL.Innerselect("Textchanged", TxtInsp1.Text);
            //       // GrdRecp1.DataSource = dt;
            //        int row = dt.Rows.Count;
            //       GrdRecp1.Rows.Clear();
            //        for (int i = 0; i < row; i++)
            //        {
            //            GrdRecp1.Rows.Add();
            //            GrdRecp1.Rows[i].Cells[0].Value = dt.Rows[i]["InspectionNo"].ToString();
            //            GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InspectDate"]).ToString("dd/MM/yyyy");
            //            GrdRecp1.Rows[i].Cells[2].Value = dt.Rows[i]["ProdNo"].ToString();
            //            GrdRecp1.Rows[i].Cells[3].Value = dt.Rows[i]["PartName"].ToString();
            //            GrdRecp1.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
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

        private void TxtInsp1_Enter(object sender, EventArgs e)
        {
            label13.Visible = true;
        }

        private void TxtInsp1_Leave(object sender, EventArgs e)
        {
            label13.Visible = false;
        }

        private void btnRejCancle_Click(object sender, EventArgs e)
        {
            try
            {
                GrdInpInsp.Visible = true;
                GrpRejReason.Visible = false;
                DTP1.Visible = true;
                DTP2.Visible = true;
                gbx1.Visible = true;
                gbx3.Visible = true;
                groupBox1.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
                GrdInnRej.Rows.Clear();
                MainVisibleStatus("Enable");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnRejOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDelRej(DtData1);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(TxtRejQty.Text);
                for (int i = 0; i < GrdInnRej.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdInnRej.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdInnRej.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdInnRej.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdInnRej.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdInnRej.Rows[i].Cells[2].Value = 0.00;
                        GrdInnRej.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rejected Quantity::" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdInnRej.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    DRow1["InspectionNo"] = Convert.ToString(com);
                    DRow1["ReasonCode"] = Convert.ToString(GrdInnRej.Rows[i].Cells[0].Value);
                    DRow1["ReasonName"] = Convert.ToString(GrdInnRej.Rows[i].Cells[1].Value);
                    DRow1["Quantity"] = Convert.ToString(GrdInnRej.Rows[i].Cells[2].Value);
                    DRow1["Type"] = Convert.ToString(GrdInnRej.Rows[i].Cells[3].Value);
                    DRow1["OperationCode"] = Convert.ToString(GrdInnRej.Rows[i].Cells[4].Value);
                    DRow1["OperationName"] = Convert.ToString(GrdInnRej.Rows[i].Cells[5].Value);
                    DRow1["TobeProduceTo"] = Convert.ToString(GrdInnRej.Rows[i].Cells[6].Value);
                    DRow1["VendorCode"] = Convert.ToString(GrdInnRej.Rows[i].Cells[7].Value);
                    DRow1["SINo"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                MainVisibleStatus("Enable");
                GrpRejReason.Visible = false;
                GrdInpInsp.Visible = true;
                gbx1.Visible = true;
                gbx3.Visible = true;
                groupBox1.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            Skip:
                return;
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
                InnerDataDelRw(DtData2);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(TxtRwQty.Text);
                for (int i = 0; i < GrdInnRw.RowCount - 1; i++)
                {
                    count = Convert.ToDouble(GrdInnRw.Rows[i].Cells[4].Value);
                    a = a + count;
                }


                for (int i = 0; i < GrdInnRw.RowCount - 1; i++)
                {

                    if (Convert.ToString(GrdInnRw.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdInnRw.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Operation Code should not be empty", SW.strCompanyName);
                        GrdInnRw.Rows[i].Cells[4].Value = 0.00;
                        GrdInnRw.Rows.Clear();
                        goto Skip;
                    }
                    if (Convert.ToString(GrdInnRw.Rows[i].Cells[2].Value) == "" || Convert.ToString(GrdInnRw.Rows[i].Cells[2].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdInnRw.Rows[i].Cells[4].Value = 0.00;
                        GrdInnRw.Rows.Clear();
                        goto Skip;
                    }
                    if (Convert.ToString(GrdInnRw.Rows[i].Cells[5].Value) == "" || Convert.ToString(GrdInnRw.Rows[i].Cells[5].Value) == null)
                    {
                        MessageBox.Show("To be Produce To should not be empty", SW.strCompanyName);
                        return;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rework Quantity:" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdInnRw.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRow2 = DtData2.NewRow();
                    DRow2["InspectionNo"] = Convert.ToString(com);
                    DRow2["OperationCode"] = Convert.ToString(GrdInnRw.Rows[i].Cells[0].Value);
                    DRow2["OperationName"] = Convert.ToString(GrdInnRw.Rows[i].Cells[1].Value);
                    DRow2["ReasonCode"] = Convert.ToString(GrdInnRw.Rows[i].Cells[2].Value);
                    DRow2["ReasonName"] = Convert.ToString(GrdInnRw.Rows[i].Cells[3].Value);
                    DRow2["Quantity"] = Convert.ToString(GrdInnRw.Rows[i].Cells[4].Value);
                    DRow2["TobeProduceTo"] = Convert.ToString(GrdInnRw.Rows[i].Cells[5].Value);
                    DRow2["VendorCode"] = Convert.ToString(GrdInnRw.Rows[i].Cells[6].Value);
                    DRow2["SINo"] = Convert.ToInt32(i + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                MainVisibleStatus("Enable");
                GrpRwReason.Visible = false;
                GrdInpInsp.Visible = true;
                gbx1.Visible = true;
                gbx3.Visible = true;
                groupBox1.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRwCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdInpInsp.Visible = true;
                GrpRwReason.Visible = false;
                GrdInnRw.Rows.Clear();
                MainVisibleStatus("Enable");
                DTP1.Visible = true;
                DTP2.Visible = true;
                gbx1.Visible = true;
                gbx3.Visible = true;
                groupBox1.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnConOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDelCon(DtData3);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(TxtConAccQty.Text);
                for (int i = 0; i < GrdInnCondAc.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdInnCondAc.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdInnRej.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdInnCondAc.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdInnCondAc.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdInnCondAc.Rows[i].Cells[2].Value = 0.00;
                        GrdInnCondAc.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Con.Accepted Quantity:" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdInnCondAc.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRow3 = DtData3.NewRow();
                    DRow3["InspectionNo"] = Convert.ToString(com);
                    DRow3["ReasonCode"] = Convert.ToString(GrdInnCondAc.Rows[i].Cells[0].Value);
                    DRow3["ReasonName"] = Convert.ToString(GrdInnCondAc.Rows[i].Cells[1].Value);
                    DRow3["Quantity"] = Convert.ToString(GrdInnCondAc.Rows[i].Cells[2].Value);
                    DRow3["SINo"] = Convert.ToInt32(i + 1);
                    DtData3.Rows.Add(DRow3);
                    DtAllocate3 = DtData3;
                }
                MainVisibleStatus("Enable");
                gbx1.Visible = true;
                gbx3.Visible = true;
                groupBox1.Visible = true;
                GrpCondReason.Visible = false;
                GrdInpInsp.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnConCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                GrdInpInsp.Visible = true;
                GrpCondReason.Visible = false;
                GrdInnCondAc.Rows.Clear();
                MainVisibleStatus("Enable");
                DTP1.Visible = true;
                DTP2.Visible = true;
                gbx1.Visible = true;
                gbx3.Visible = true;
                groupBox1.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtProdDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtInspDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}



            //if (BtnSubmit.Text == "&Submit")
            //{
            //    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
            //    {
            //        _intInc_No = SW.SWGetMaxCode("Tbl_InpInspHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            //        TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No));
            //        TxtInspDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //    }
            //}


            TxtInspDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            if (TxtLocationCode.Text != "")
            {
                TxtAccYear.Text = MdlAuto.StrAccYearNew;
                _intInc_No = SW.SWGetLastRecord("Tbl_InpInspHd", "IncNo", "LocationCode", "AccYear", TxtAccYear.Text, TxtLocationCode.Text);
                TxtInspNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No - 1));
                string sp = TxtInspNo.Text;
                String b, c, d, f;
                b = TxtLocationCode.Text;
                c = TxtInspNo.Text;
                d = "/" + TxtAccYear.Text;
                f = b.ToString() + c.ToString() + d.ToString();
                String a = SW.SWGet_Name("InspectionNo", "Tbl_InpInspHd", "InspectionNo", f.ToString());
                String issuedt = SW.SWGet_Name("InspectDate", "Tbl_InpInspHd", "InspectionNo", a.ToString());
                if ((Convert.ToDateTime(issuedt) <= Convert.ToDateTime(TxtInspDate.Text)))
                {
                    TxtInspDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                }

                else
                {
                    MessageBox.Show("Don't Select the Previous Inspection date");
                    TxtInspDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    return;

                }

            }
        }

        private void tbinp_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbinp.SelectedTab.Text == "Edit")
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    GrdInnCondAc.Rows.Clear();
                    GrdInnRej.Rows.Clear();
                    GrdInnRw.Rows.Clear();
                    GrdInpInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    //if (TxtLocationCode.Text == "")
                    //{
                    //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    //}
                    StrAction = "Save";
                    FillGrid1();
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "InProcess Inspection");
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {                      
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData3.Rows.Clear();
                        GrdInnCondAc.Rows.Clear();
                        GrdInnRej.Rows.Clear();
                        GrdInnRw.Rows.Clear();
                        GrdInpInsp.Rows.Clear();
                        SW.SWCntrlsClear(this);

                        //if (TxtLocationCode.Text == "")
                        //{
                        //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        //}
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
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
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLocCode, LblHelp, 0);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
            CodeGen();
        }

        private void TxtInspDate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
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
                    System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text)); DataSet DS = new DataSet();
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

        private void BtnDrawUpload_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = true;
            PnlUpload.BringToFront();
        }

        private void TxtPartCode_TextChanged(object sender, EventArgs e)
        {
            if (TxtPartCode.Text != "")
            {
                BtnDrawUpload.Enabled = true;
            }
            else
            {
                BtnDrawUpload.Enabled = false;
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
                                       string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\InProcessInspection";

                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;

                                       string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\InProcessInspection\\" + fileName + "." + sps.Last();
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
                                   string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\InProcessInspection";

                                   string sourceFile = System.IO.Path.Combine(sourcePath);
                                   UplodeFile = System.IO.Path.Combine(sourcePath);
                                   string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                   if (!System.IO.Directory.Exists(targetPath))
                                   {
                                       System.IO.Directory.CreateDirectory(targetPath);
                                   }
                                   UplodeFile = destFile;

                                   string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\InProcessInspection\\" + fileName + "." + sps.Last();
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

        private void GrdRecp1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                //if (e.Control && e.KeyCode == Keys.C)
                //{
                //    DataObject d = GrdRecp1.GetClipboardContent();
                //    Clipboard.SetDataObject(d);
                //    e.Handled = true;
                //    count = 0;
                //}
                //else if (e.Control && e.KeyCode == Keys.V)
                //{
                //    if (count == 0)
                //    {

                //        string CopiedContent = Clipboard.GetText();
                //        string[] Lines = CopiedContent.Split('\n');
                //        int StartingRow = GrdRecp1.CurrentCell.RowIndex;
                //        int StartingColumn = GrdRecp1.CurrentCell.ColumnIndex;
                //        foreach (var line in Lines)
                //        {
                //            if (StartingRow <= (GrdRecp1.Rows.Count - 1))
                //            {
                //                string[] cells = line.Split('\t');
                //                int ColumnIndex = StartingColumn;
                //                for (int i = 0; i < cells.Length && ColumnIndex <= (GrdRecp1.Columns.Count - 1); i++)
                //                {
                //                    GrdRecp1[ColumnIndex++, StartingRow].Value = cells[i];
                //                }
                //                StartingRow++;
                //            }
                //        }
                //    }
                //    else
                //    {
                //        Clipboard.Clear();
                //        return;
                //    }
                //}
               // SW.CopyAndPaste(GrdRecp1, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show("Paste wrong DataType");
                return;
            }           
        }

        private void GrdRecp1_DataError(object sender, DataGridViewDataErrorEventArgs anError)
        {
            //SW.CopyAndPasteErrorHandle("", GrdRecp1, anError);
        }

        private void GrdInpInsp_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            SW.CopyAndPasteErrorHandle("", GrdInpInsp, e);
        }

        private void GrdInnRej_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdRecp1_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdRecp1);
        }

        private void TxtLocationSCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationSCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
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

        private void TxtLocationSCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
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

        private void TxtLocationSCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
            CodeGen();
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationSCode  .Text != "" )
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location code is must");
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationSCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PartNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Location code is must");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        if (TxtLocationSCode.Text != "")
                        {
                            Callsearch("PartNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Location code is must");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtLocationSCode .Text != "" )
            {
                FillGrid();
            }

            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }   
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try 
             {
                clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
          
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }      
        }

        public void clear()
        {
            TxtLocationSCode.Clear();
            TxtLocationSName.Clear();
            TxtInsp1.Clear();
            TxtSPartNo.Clear();
            TxtEditJobcard.Clear();
            //GrdRecp1.Rows.Clear();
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
            //FillGrid();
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
            //FillGrid();
        }

        private void tbinp_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (tbinp.SelectedTab.Text == "Edit")
                {
                    //GrdRecp1 .Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    BtnSubmit.Enabled = true;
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
                        //GrdRecp1.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        BtnSubmit.Enabled = true;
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text != "Insprocess Inspection")
            {
                TxtProdNo.Enabled = true ;
                TxtProdQty.ReadOnly = true;
                TxtPartCode.Clear();
                TxtPartName.Clear();
                TxtJobCardNo.Clear();
                TxtProdQty.Clear();
                GrdInpInsp.Rows.Clear();
               
            }
            else if (CmbType.Text != "Setup Inspection")
            {
                TxtProdNo.Enabled = true;
                TxtProdNo.Clear();
                TxtPartCode.Clear();
                TxtPartName.Clear();
                TxtJobCardNo.Clear();
                TxtProdQty.Clear();
                GrdInpInsp.Rows.Clear();
            }
            else if (CmbType.Text == "Setup Inspection")
            {
                setupinspectionsdt();
                TxtProdNo.Clear();
                TxtPartCode.Clear();
                TxtPartName.Clear();
                TxtJobCardNo.Clear();
                TxtProdQty.Clear();
            }

        }
        public void setupinspectionsdt()
        {
            try
            {

                Dt2 = BL.FlowDetails("SelectInnerSetup", TxtPartCode.Text, 0, "", "");
                int row = Dt2.Rows.Count;
                GrdInpInsp.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdInpInsp.Rows.Add();
                    GrdInpInsp.Rows[i].Cells[0].Value = Dt2.Rows[i]["Characters"].ToString();
                    GrdInpInsp.Rows[i].Cells[1].Value = Dt2.Rows [i]["Specification"].ToString ();//Convert.ToDateTime(Dt2.Rows[i]["InspectDate"]).ToString("dd/MM/yyyy");
                    GrdInpInsp.Rows[i].Cells[2].Value = Dt2.Rows[i]["TMinSign"].ToString();
                    GrdInpInsp.Rows[i].Cells[3].Value = Dt2.Rows[i]["TMaxSign"].ToString();
                    GrdInpInsp.Rows[i].Cells[4].Value = Dt2.Rows[i]["Classification"].ToString();
                    GrdInpInsp.Rows[i].Cells[5].Value = Dt2.Rows[i]["MethOfCheck"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Inprocessinspectionsdt()
        {
            try
            {

                Dt1 = BL.FlowDetails("SelectInner", TxtPartCode.Text, 0, "", "");
                int row = Dt1.Rows.Count;
                GrdInpInsp.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdInpInsp.Rows.Add();
                    GrdInpInsp.Rows[i].Cells[0].Value = Dt1.Rows[i]["Characters"].ToString();
                    GrdInpInsp.Rows[i].Cells[1].Value = Dt1.Rows[i]["Specification"].ToString();//Convert.ToDateTime(Dt2.Rows[i]["InspectDate"]).ToString("dd/MM/yyyy");
                    GrdInpInsp.Rows[i].Cells[2].Value = Dt1.Rows[i]["TMinSign"].ToString();
                    GrdInpInsp.Rows[i].Cells[3].Value = Dt1.Rows[i]["TMaxSign"].ToString();
                    GrdInpInsp.Rows[i].Cells[4].Value = Dt1.Rows[i]["Classification"].ToString();
                    GrdInpInsp.Rows[i].Cells[5].Value = Dt1.Rows[i]["MethOfCheck"].ToString();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (CmbType.Text != "Insprocess Inspection")
                    {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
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

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (CmbType.Text != "Insprocess Inspection")
                {
                    if (TxtJobCardNo.Text != "")
                    {
                        Callsearch("PARTNO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("select the jobcardNo", SW.strCompanyName);
                    }
                }

            }
        }

        private void TxtPartCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "Insprocess Inspection")
                    {
                        int keyCode = (int)Keys.F1;

                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PARTNO");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "Insprocess Inspection")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("PARTNO");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpeCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (CmbType.Text != "Insprocess Inspection")
                {
                    if (TxtPartCode.Text != "")
                    {
                        Callsearch("OPR");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select the Part code",SW.strCompanyName);
                        TxtPartCode.Focus();

                    }
                }

            }
            else
            {
                TxtLocationCode.Focus();
            }
        }

        private void TxtProdQty_Leave(object sender, EventArgs e)
        {
            //if (Convert.ToDouble(TxtProdQty.Text) > 0)
            //{
            //    double qty = Convert.ToDouble(SW.SWGetTblFld("Qty", "ViwJobCardProdPndNew", "JobcardNo", TxtJobCardNo.Text, "", "", "", ""));
            //    if (Convert.ToDouble(TxtProdQty.Text) <= qty)
            //    {
            //        TxtProdQty.Text = "";

            //    }
            //    else
            //        MessageBox.Show("Production Qty is " + qty + "", SW.strCompanyName);
            //    TxtProdQty.Focus();
            //}
        }

        private void TxtProdQty_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtProdNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void button3_Click(object sender, EventArgs e)
        {

            //if (Convert.ToString(TxtInspNo.Text) != "")
            //{
            //    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
            //    if (result == DialogResult.OK) // Test result.
            //    {
            //        string file = openFileDialog1.FileName;
            //        String filename = DialogResult.ToString();
            //        TxtCert1.Text = file;
            //        FileExtension = Path.GetExtension(Convert.ToString(TxtCert1.Text));
            //    }
            //}
            //TxtCert1.Clear();
            String Path = Convert.ToString(TxtCert1.Text);
            string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-1");
            FileCopy(Path, item);
            TxtCert1.Text = Convert.ToString(TxtCert1.Text);
            DataTable dt = new DataTable();
            string com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
            dt = BL.InpInspEntry("Certificateinsert", com.ToString(), TxtAccYear.Text,
          TxtInspNo.Text, TxtInspDate.Text, TxtProdNo.Text, TxtProdDate.Text, TxtShift.Text,
          TxtPartCode.Text, TxtPartName.Text, TxtJobCardNo.Text, TxtOpeCode.Text,
          TxtOpeName.Text, TxtProdQty.Text, TxtAccQty.Text, TxtConAccQty.Text, TxtRwQty.Text,
          TxtRejQty.Text, TxtSampQty.Text, TxtInspBy.Text, TxtApproveBy.Text, TxtRemarks.Text,
          SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
          DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate5, TxtLocationCode.Text,
          TxtCert1.Text, TxtCert2.Text, TxtCert3.Text, TxtCert4.Text, TxtCert5.Text, CmbType.Text, CmbInspType.Text, TxtMGrnno.Text, TxtMItemCode.Text,
          CboDisAssemble.Text, TxtLotNo.Text, TxtOpName.Text);

            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PnlUpload.Visible = false;

        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            groupBox2.Visible = false;
        }

        private void TxtMGrnno_MouseClick(object sender, MouseEventArgs e)
        {
            groupBox2.Visible = true;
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
            dt = BL.Innerselect("ShowAll", TxtInsp1.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtLocationSCode.Text, 0, 0,"");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void TxtEditJobcard_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationSCode.Text != "")
            {
                Callsearch("JobcardNoEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location code is must");
            }
        }

        private void TxtEditJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationSCode.Text != "")
                {
                    
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("JobcardNoEdit");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                   
                }
                else
                {
                    MessageBox.Show("Location code is must");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEditJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtLocationSCode.Text != "")
                {
                    Callsearch("JobcardNoEdit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InpInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location code is must");
                }
            }
        }

        private void btnExport_Click(object sender, EventArgs e)
        {
            try
            {
                Ex();
                SaveFileDialog SD = new SaveFileDialog();
                SD.Filter = "Excel (*.xls)|*.xls";
                if (c1FlexGrid1.Rows.Count > 1)
                {
                    if (SD.ShowDialog() == DialogResult.OK)
                    {
                  
                        c1FlexGrid1.SaveExcel(SD.FileName, FileFlags.IncludeFixedCells);
                        System.Diagnostics.Process.Start(SD.FileName);

                    }
                }
                //c1FlexGrid1.Rows.Count = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void Ex()
        {


            if (MdlAuto.CompanyName == "RJ ENTERPRISES")
            {

                //SqlConnection con;
                //con = SW.SwotConnection();
                //DataSet ds = new DataSet();
                //SqlDataAdapter sda = new SqlDataAdapter("select Character,Specification,ToleranceMin,ToleranceMax,Classification,MethodOfInsp,P1,P2,P3,P4,P5,P6,P7,P8,P9,P10,Remarks,SINo from Tbl_FlowProcessInner where ItemCode='" + TxtPartCode.Text + "' and RetItemCode='" + TxtOpeCode.Text + "'", con);
               // sda.Fill(ds, "Tbl_FlowProcessInner");
                //int row = ds.Tables[0].Rows.Count;
                //DataTable DTU = new DataTable();
                ////DataTable DTS = new DataTable();


                SqlConnection con;
                con = SW.SwotConnection();
                DataSet ds = new DataSet();
                SqlDataAdapter sda = new SqlDataAdapter("select Characters,Specification,TolMinimum,TolMaximum,Classification,MethOfCheck from Tbl_FlowProcessInner where ItemCode='" + TxtPartCode.Text + "' and RetItemCode='" + TxtOpeCode.Text + "'", con);
      

                sda.Fill(ds, "Tbl_FlowProcessInner");
                int row = ds.Tables[0].Rows.Count;
                DataTable DTS = ds.Tables[0];
                if (DTS.Rows.Count > 1)
                {
                
                    c1FlexGrid1.DataSource = DTS;
                    //C1.Win.C1FlexGrid.Row r;
                    //r = c1FlexGrid1.Rows.Add();
                    //r[1] = "P1";
                    //r[1] = "P2";
                    //r[1] = "P3";
                    //r[1] = "P4";
                    //r[1] = "P5";
                    //r[1] = "P6";
                    //r[1] = "P7";
                    //r[1] = "P8";
                    //r[1] = "P9";
                    //r[1] = "P10";


                 

                }

            }
            else
            {
                MessageBox.Show("No Data Found");
            }

        }

        private void Btndownload_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtFilePath.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                    ImportExcelDatas(TxtFilePath.Text);
                    {

                        StrAction = "Save";

                        MessageBox.Show("Excel Sheet Uploaded Successfully");
                        TxtFilePath.Text = "";
                    }
                }
                DisplayUpload();


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_InpInspExcel2";
            myexceldataquery = "select Characters,Specification,TolMinimum,TolMaximum,Classification,MethOfCheck,P1,P2,P3,P4,P5,P6,P7,P8,P9,P10,Remarks from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);

                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayUpload()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                DataTable dt = new DataTable();
                dt = BL.Innerselect("SelectUpload", com, "", "", "", "", 0, 0,"");
                GrdInpInsp.Rows.Clear();
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdInpInsp.Rows.Add();
                        GrdInpInsp.Rows[i].Cells[0].Value = dt.Rows[i]["Characters"].ToString();
                        GrdInpInsp.Rows[i].Cells[1].Value = dt.Rows[i]["Specification"].ToString();
                        GrdInpInsp.Rows[i].Cells[2].Value = dt.Rows[i]["TolMinimum"].ToString();
                        GrdInpInsp.Rows[i].Cells[3].Value = dt.Rows[i]["TolMaximum"].ToString();
                        GrdInpInsp.Rows[i].Cells[4].Value = dt.Rows[i]["Classification"].ToString();
                        GrdInpInsp.Rows[i].Cells[5].Value = dt.Rows[i]["MethOfCheck"].ToString();
                        GrdInpInsp.Rows[i].Cells[6].Value = dt.Rows[i]["P1"].ToString();
                        GrdInpInsp.Rows[i].Cells[7].Value = dt.Rows[i]["P2"].ToString();
                        GrdInpInsp.Rows[i].Cells[8].Value = dt.Rows[i]["P3"].ToString();
                        GrdInpInsp.Rows[i].Cells[9].Value = dt.Rows[i]["P4"].ToString();
                        GrdInpInsp.Rows[i].Cells[10].Value = dt.Rows[i]["P5"].ToString();
                        GrdInpInsp.Rows[i].Cells[11].Value = dt.Rows[i]["P6"].ToString();
                        GrdInpInsp.Rows[i].Cells[12].Value = dt.Rows[i]["P7"].ToString();
                        GrdInpInsp.Rows[i].Cells[13].Value = dt.Rows[i]["P8"].ToString();
                        GrdInpInsp.Rows[i].Cells[14].Value = dt.Rows[i]["P9"].ToString();
                        GrdInpInsp.Rows[i].Cells[15].Value = dt.Rows[i]["P10"].ToString();
                        GrdInpInsp.Rows[i].Cells[16].Value = dt.Rows[i]["Remarks"].ToString();
                        //if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", dt.Rows[i]["Character"].ToString(),
                        //    "Specification", dt.Rows[i]["Specification"].ToString(), "ItemCode", TxtPartCode.Text) == false)
                        //{
                            GrdInpInsp.Rows[i].Cells[0].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[1].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[2].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[3].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[4].ReadOnly = true;
                            GrdInpInsp.Rows[i].Cells[5].ReadOnly = true;
                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void GrdInpInsp_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        //{
        //    if (e.RowIndex < 0) return;

        //    // Input columns: 6 to 15 (index 5 to 14)
        //    if (e.ColumnIndex >= 5 && e.ColumnIndex <= 14)
        //    {
        //        decimal minVal = 0, maxVal = 0, inputVal = 0;

        //        bool minOk = decimal.TryParse(
        //            GrdInpInsp.Rows[e.RowIndex].Cells[2].Value + "", out minVal);

        //        bool maxOk = decimal.TryParse(
        //            GrdInpInsp.Rows[e.RowIndex].Cells[3].Value + "", out maxVal);

        //        bool inputOk = decimal.TryParse(
        //            GrdInpInsp.Rows[e.RowIndex].Cells[e.ColumnIndex].Value + "", out inputVal);

        //        if (minOk && maxOk && inputOk)
        //        {
        //            if (inputVal < minVal || inputVal > maxVal)
        //            {
        //                e.CellStyle.BackColor = Color.Red;
        //                e.CellStyle.ForeColor = Color.White;
        //                TxtAccQty.Enabled = false;
        //                TxtAccQty.Text = "0";
        //            }
        //            else
        //            {
        //                e.CellStyle.BackColor = Color.White;
        //                e.CellStyle.ForeColor = Color.Black;
        //                TxtAccQty.Enabled = true;
        //                TxtAccQty.Text = "0";
        //            }
        //        }
        //    }
        //}
        private void GrdInpInsp_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            // Check if the edited cell is an input column (6 to 15, which is Index 5 to 14)
            if (e.RowIndex >= 0 && e.ColumnIndex >= 6 && e.ColumnIndex <= 15)
            {
                decimal minVal = 0, maxVal = 0, inputVal = 0;
                DataGridViewRow currentRow = GrdInpInsp.Rows[e.RowIndex];

                // 1. Get Tolerance Min (Column 2 = Index 1) and Max (Column 3 = Index 2)
                bool minOk = decimal.TryParse(currentRow.Cells[2].Value + "", out minVal);
                bool maxOk = decimal.TryParse(currentRow.Cells[3].Value + "", out maxVal);

                // 2. Get the current Input Value
                bool inputOk = decimal.TryParse(currentRow.Cells[e.ColumnIndex].Value + "", out inputVal);

                if (minOk && maxOk && inputOk)
                {
                    // 3. Compare: if less than Min OR greater than Max
                    if (inputVal < minVal || inputVal > maxVal)
                    {
                        // Set color to RED for the specific cell
                        currentRow.Cells[e.ColumnIndex].Style.BackColor = Color.Red;
                        currentRow.Cells[e.ColumnIndex].Style.ForeColor = Color.White;

                        // Reset Accepted Quantity
                        TxtAccQty.Text = "0";
                        TxtAccQty.Enabled = false;

                        MessageBox.Show("Value is out of range! Setting Accepted Quantity to 0.");
                    }
                    else
                    {
                        // Set color back to default if value is correct
                        currentRow.Cells[e.ColumnIndex].Style.BackColor = Color.White;
                        currentRow.Cells[e.ColumnIndex].Style.ForeColor = Color.Black;

                        // Re-enable TxtAccQty only if NO other cells are red
                        CheckForAnyRedCells();
                    }
                }
            }
        }

        private void CheckForAnyRedCells()
        {
            bool hasError = false;
            foreach (DataGridViewRow row in GrdInpInsp.Rows)
            {
                for (int i = 6; i <= 15; i++) // Check all input columns
                {
                    if (row.Cells[i].Style.BackColor == Color.Red)
                    {
                        hasError = true;
                        break;
                    }
                }
            }

            if (!hasError)
            {
                TxtAccQty.Enabled = true;
                // Optional: Set back to original production quantity
                // TxtAccQty.Text = TxtProdQty.Text; 
            }
        }

        private void TxtAccQty_TextChanged(object sender, EventArgs e)
        {
            //decimal minVal = 6;   // 2nd column value
            //decimal maxVal = 15;  // 3rd column value
            //decimal accQty;

            //if (decimal.TryParse(TxtAccQty.Text, out accQty))
            //{
            //    if (accQty < minVal || accQty > maxVal)
            //    {
            //        TxtAccQty.BackColor = Color.Red;
            //        TxtAccQty.ForeColor = Color.White;
            //        TxtAccQty.ReadOnly = true;   // ❌ Not editable
            //    }
            //    else
            //    {
            //        TxtAccQty.BackColor = Color.White;
            //        TxtAccQty.ForeColor = Color.Black;
            //        TxtAccQty.ReadOnly = false;  // ✅ Editable
            //    }
            //}
        }



    
    }
}
