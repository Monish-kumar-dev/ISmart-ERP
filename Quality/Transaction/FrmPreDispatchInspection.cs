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


namespace SWOT_MFG
{
    public partial class FrmPreDispatchInspection : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int IncNo;
        String StrAction, ErrorResult, TmpInc;
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtAllocate7 = new DataTable();


        DataTable DtData4 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataRow DRow4 = null;

        DataRow DRow7 = null;
        int _intIncNo;
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";

        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmPreDispatchInspection(string PreInspectionNo="")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(PreInspectionNo))
            {
                tbFin.TabPages.Remove(Edit);
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                string sp = (Convert.ToString(PreInspectionNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtEntryNo.Text = Convert.ToString(PreInspectionNo).Substring(sps[0].Length - 5, 5);
                //TxtLocationCode.Text = Convert.ToString(PreInspectionNo).Substring(sps[0].Length - 5, 5);
                TxtAccYear.Text = sps[1];
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_PredisInspHd", "EntryNo", PreInspectionNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                DisplayHeaderTable("SelectHd", PreInspectionNo);
                DisplayDtTable("SelectDt", PreInspectionNo);

            }
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit") //&& TxtLocationCode.Text != "")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PredisInspHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Accyear", TxtAccYear.Text);
                    TxtEntryNo.Text = "PI" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtEntryDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Character", typeof(string)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData.Columns.Add(new DataColumn("Tolerancemin", typeof(string)));
            DtData.Columns.Add(new DataColumn("Tolerancemax", typeof(string)));
            DtData.Columns.Add(new DataColumn("Classification", typeof(String)));
            DtData.Columns.Add(new DataColumn("Method", typeof(String)));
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
            DtData.Columns.Add(new DataColumn("Judgement", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("Type", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdRecInsp.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Character"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[0].Value);
                DRow["Specification"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[1].Value);
                DRow["Tolerancemin"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[2].Value);
                DRow["Tolerancemax"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[3].Value);           
                DRow["Method"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[4].Value);
                DRow["P1"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[5].Value);
                DRow["P2"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[6].Value);
                DRow["P3"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[7].Value);
                DRow["P4"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[8].Value);
                DRow["P5"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[9].Value);
                DRow["P6"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[10].Value);
                DRow["P7"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[11].Value);
                DRow["P8"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[12].Value);
                DRow["P9"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[13].Value);
                DRow["P10"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[14].Value);               
                DRow["Judgement"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[15].Value);
                DRow["Remarks"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[16].Value);
                DRow["Type"] = Convert.ToString(GrdRecInsp.Rows[i].Cells[17].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate7 = DtData7;
            DtAllocate4 = DtData4;
            DtInsert = BL.PreDispatchInsp(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtEntryDate.Text, _intIncNo.ToString(), TxtCustcode.Text, TxtCustName.Text, TxtPrdCode.Text,
            TxtInvQty.Text,TxtPreBy.Text,TxtRevDate.Text,SWOT_MFG.MdlAuto.StrUserName,TxtLotQty.Text,TxtInvoiceNo.Text,TxtInvDate.Text,
            FlagType, DtAllocate, TxtFinalJobcardNo.Text, DtAllocate7, TxtreportName.Text,
            TxtSampQty.Text, TxtTest.Text, DTPTest.Text, TxtCert1.Text, TxtCert2.Text, TxtCert3.Text, TxtCert4.Text, TxtCert5.Text, DtAllocate4);
            ErrorResult = SW.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Inspection No" + " " + Convert.ToString(TxtEntryNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    if (TxtreportName.Text == "")
                    {
                        FrmRptView frmrep = new FrmRptView("Reports\\PredispatchInsp.rpt", ("({Tbl_PredisInspHd.InvoiceNo} = '") + Convert.ToString(TxtInvoiceNo.Text) + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();
                    }
                    else
                    {
                        FrmRptView frmrep = new FrmRptView("Reports\\" + TxtreportName.Text + ".rpt", ("({Tbl_PredisInspHd.InvoiceNo} = '") + Convert.ToString(TxtInvoiceNo.Text) + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();
                    }
                }

                SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData7.Rows.Clear();
                DtData4.Rows.Clear();
                GrdLot.Rows.Clear();
                GrdRecInsp.Rows.Clear();               
                SW.SWCntrlsClear(this);              
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
                FillGrid();             
                //BtnLotNoRequired.Visible = true;              
                CodeGen();
                txtPrepare.Text = MdlAuto.StrUserName;
                TxtPreBy.Text = MdlAuto.StrLoginEmployeeCode;

                ///      Dtp1.Value = DateTime.Now;
                TxtLocationCode.Focus();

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
              
                    case "Location":
                        //SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "Location", "LocationCode", " LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        break;
                    case "InvoiceNo":
                        SW.SWComSearch("select distinct a.InvoiceNo,a.InvoiceDate,a.CustomerCode,a.CustomerName,a.PartCode,b.CustomerPartNo,a.Qty from ViwPredispPnd a,Tbl_Itemhd b where 1=1  and a.PartCode=b.ItemCode and a.LocationCode='" + TxtLocationCode.Text + "' and a.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and a.InvoiceDate>='2017-06-01'", "InvoiceNo", "a.InvoiceNo", "a.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "a.CustomerCode", "Customer Code", "a.CustomerName", "Customer Name", "a.PartCode", "Part Code", "b.CustomerPartNo", "Customer PartNo", "a.Qty", "Qty", "", 0, "");
                        break;
                    case "Report":
                        SW.SWComSearch("select distinct ReportName from Tbl_QualitySettingScreen ", "Report", "ReportName", "", this, "", "Report Name", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                   
                     case "SLocation":
                        string str1 = "select distinct a.LocationCode,b.LocationName from Tbl_PredisInspHd a,Tbl_Location b where a.LocationCode=b.LocationCode";

                        if (TxtSEntryNo.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "a.EntryNo=" + "'" + TxtSEntryNo.Text + "'";
                        }
                        if (TxtProCode.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "a.PartCode=" + "'" + TxtProCode.Text + "'";
                        }
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "a.EntryDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                        }
                        SW.SWComSearch(str1, "SLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                     break;
                        case "SEntryNo":
                        string str2 = "select distinct a.EntryNo,a.EntryDate from Tbl_PredisInspHd a where 1=1 ";

                        if (TxtLocCode.Text != "")
                        {
                            str2 = str2 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtProCode.Text != "")
                        {
                            str2 = str2 + " " + "and" + " " + "a.PartCode=" + "'" + TxtProCode.Text + "'";
                        }
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            str2 = str2 + " " + "and" + " " + "a.EntryDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                        }
                        SW.SWComSearch(str2, "SEntryNo", "a.EntryNo", "a.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                        case "SPartCode":
                        string str3 = "select distinct a.PartCode,b.ItemName,b.CustomerPartNo from Tbl_PredisInspHd a,Tbl_ItemHd b where a.PartCode=b.ItemCode  ";

                        if (TxtLocCode.Text != "")
                        {
                            str3 = str3 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtSEntryNo.Text != "")
                        {
                            str3 = str3 + " " + "and" + " " + "a.EntryNo=" + "'" + TxtSEntryNo.Text + "'";
                        }
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            str3 = str3 + " " + "and" + " " + "a.EntryDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                        }
                        SW.SWComSearch(str3, "SPartCode", "a.PartCode", "b.ItemName", this, "where", "Part Code", "Part Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                        case "JobcardNo":
                        String StrSql1 = "select * from (select a.InspNo,a.JobCardNo,a.Qty from ViwPredispFinalPnd a   where  a.LocationCode='" + TxtLocationCode.Text + "' and a.PartNo='" + TxtInspItemCode.Text + "'  and a.InvoiceNo='" + TxtInspInvoiceNo.Text + "' and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "') as a";
                        SW.SWComSearch(StrSql1, "JobcardNo", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.Qty", "Qty", "", "", "", "", "", "", "", "", "", 0, "");                        

                        //SW.SWComSearch("select a.InspNo,b.JobCardNo,a.AcceptedQty from Tbl_FinalInspHd a,Tbl_FinalInspJob b,Tbl_InvoiceJobCard c  where a.InspNo=b.InspNo and b.JobCardNo=c.JobCardNo and a.PartNo=c.PartCode  and a.LocationCode='" + TxtLocationCode.Text + "' and a.PartNo='" + TxtPrdCode.Text + "' and b.JobCardNo='" + TxtInvoiceJobcardNo.Text + "' and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "JobcardNo", "a.InspNo", "a.JobCardNo", this, "where", "Inspection No", "JobCard No", "Desc", "a.AcceptedQty", "Accepted Qty", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        case "Description":
                        String StrSql4 = "select a.GRNNo,a.InspNo,a.Qty from  viwscGrnInspPnd a where a.JobCardNo='" + TxtJob.Text + "'and a.OpCode in(select Distinct OperationCode from Tbl_QualitySettingScreenOpe)";
                            // and a.OpCode in(select )";
                        SW.SWComSearch(StrSql4, "Description", "a.GRNNo", "a.InspNo", this, "", "GRN No", "Sc InspNo", "Desc", "a.Qty", "Qty", "", "", "", "", "", "", "", "", "", 0, "");                        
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
                    case "SLocation":
                        TxtLocCode.Text= FrmView.listvar;
                        TxtLocName.Text=FrmView.ListSubVar;
                        break;
                     
                    case "SEntryNo":
                        TxtSEntryNo.Text= FrmView.listvar;
                        break;
                    case "Report":
                        TxtreportName.Text = FrmView.listvar;
                        break;
                    case "SPartCode":
                        TxtProCode.Text=FrmView.listvar;
                        TxtProName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtSEntryNo.Focus();
                        break;
                    case "InvoiceNo":
                        TxtInvoiceNo.Text = FrmView.listvar;
                        TxtInvDate.Text = FrmView.ListSubVar;
                        TxtCustcode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        TxtPrdCode.Text = FrmView.ListSubVar3;
                        TxtCustPart.Text = FrmView.ListSubVar4;
                        TxtInvQty.Text = FrmView.ListSubVar5;
                        TxtLotQty.Text = FrmView.ListSubVar5;
                        TxtPrdName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar3);
                       // TxtInvoiceJobcardNo.Text = SW.SWGet_NameTwo("JobCardNo", "ViwPredispPnd", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar3);
                        DisplayPartSpec(FrmView.ListSubVar3);
                        break;

                    //case "JobcardNo":
                    //    TxtFinalInspectionNo.Text = FrmView.listvar;
                    //    TxtFinalJobcardNo.Text = FrmView.ListSubVar;
                    //    TxtLotQty.Text = FrmView.ListSubVar1;
                    //    break;
                    case "JobcardNo":

                        int RowCount = GrdLot.RowCount;
                        if ((GrdLot.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdLot, FrmView.listvar,FrmView.ListSubVar, 0,1))
                            {
                                GrdLot.Rows.Add();
                                GrdLot.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdLot.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdLot.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                string a=SW.SWGet_Name("InspDt", "ViwPredispFinalPnd", "InspNo", FrmView.listvar);
                                GrdLot.Rows[RowCount - 1].Cells[3].Value =Convert.ToDateTime(a).ToString("dd/MM/yyyy");
                             
                            }
                            else
                            {
                                MessageBox.Show("Inspection No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdLot, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                            {
                                GrdLot.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdLot.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdLot.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                string a = SW.SWGet_Name("InspDt", "ViwPredispFinalPnd", "InspNo", FrmView.listvar);
                                GrdLot.CurrentRow.Cells[3].Value = Convert.ToDateTime(a).ToString("dd/MM/yyyy");
                             
                            }
                            else
                            {
                                MessageBox.Show("Inspection No Already Exists", SW.strCompanyName);
                            }
                        }
                        SW.SWRowHeaderNo(GrdLot);
                       // DisScGrnDetails(FrmView.ListSubVar);
                        break;

                    case "Description":
                        int RowCount1 = FlexScGrnInp.Rows.Count;
                        if ((FlexScGrnInp.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlexScGrnInp, FrmView.listvar, 1))
                            {
                                RowCount1 = FlexScGrnInp.Rows.Count;
                                FlexScGrnInp[RowCount1 - 1, 1] = FrmView.listvar;
                                FlexScGrnInp[RowCount1 - 1, 2] = FrmView.ListSubVar;
                                FlexScGrnInp[RowCount1 - 1, 3] = FrmView.ListSubVar1;
                            }
                            else
                            {
                                MessageBox.Show("This Grn No Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexScGrnInp);
                        }
                        else
                        {
                            int selectRow1 = FlexScGrnInp.Row;
                            if (SW.SWFlexGridCheckReapted(FlexScGrnInp, FrmView.listvar, 1))
                            {
                                FlexScGrnInp[selectRow1, 1] = FrmView.listvar;
                                FlexScGrnInp[selectRow1, 2] = FrmView.ListSubVar;
                                FlexScGrnInp[selectRow1, 3] = FrmView.ListSubVar1;
                            }
                            else
                            {
                                MessageBox.Show("This Grn No  Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexScGrnInp);
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisScGrnDetails(String WoNo)
        {

            DataTable DtCertificate = new DataTable();
            DtCertificate = BL.PredispInspSelect("SelectScGrnInpDetails", WoNo, TxtInspItemCode.Text, TxtInspQty.Text, "", "", "", "");
            int row = DtCertificate.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexScGrnInp.Rows.Count += 1;
                    FlexScGrnInp[FlexScGrnInp.Rows.Count - 1, 1] = DtCertificate.Rows[i]["GRNNo"].ToString();
                    FlexScGrnInp[FlexScGrnInp.Rows.Count - 1, 2] = DtCertificate.Rows[i]["InspNo"].ToString();
                    FlexScGrnInp[FlexScGrnInp.Rows.Count - 1, 3] = DtCertificate.Rows[i]["AccptQty"].ToString();
                    //i += 1;
                }
                SW.SWRowHeaderNocomp(FlexScGrnInp);
            }

        }
        public void LotQty()
        {
            double LotAdvQty = 0.00, LotTotQty = 0.00, LotQuantity = 0.00, LotQuantity1 = 0.00;

            for (int i = 0; i < GrdLot.Rows.Count; i++)
            {
                LotQuantity = Convert.ToDouble(GrdLot.Rows[i].Cells[2].Value);
                LotQuantity1 = LotQuantity1 + LotQuantity;

            }
            txtLottotal.Text = LotQuantity1.ToString();

        }
        public void DisplayDtBinTable(String FlagType, String EntryNo)
        {
            try
            {
                DtData7 = BL.PredispInspSelect("SelectInspectionDetails", EntryNo, "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String FlagType,String EntryNo)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.PredispInspSelect("SelectDt", EntryNo, "", "", "", "", "", "");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdRecInsp.Rows.Add();
                        GrdRecInsp.Rows[i].Cells[0].Value = DT.Rows[i]["Character"].ToString();
                        GrdRecInsp.Rows[i].Cells[1].Value = DT.Rows[i]["Specification"].ToString();
                        GrdRecInsp.Rows[i].Cells[2].Value = DT.Rows[i]["Tolerancemin"].ToString();
                        GrdRecInsp.Rows[i].Cells[3].Value = DT.Rows[i]["Tolerancemax"].ToString();                    
                        GrdRecInsp.Rows[i].Cells[4].Value = DT.Rows[i]["Method"].ToString();
                        GrdRecInsp.Rows[i].Cells[5].Value = DT.Rows[i]["P1"].ToString();
                        GrdRecInsp.Rows[i].Cells[6].Value = DT.Rows[i]["P2"].ToString();
                        GrdRecInsp.Rows[i].Cells[7].Value = DT.Rows[i]["P3"].ToString();
                        GrdRecInsp.Rows[i].Cells[8].Value = DT.Rows[i]["P4"].ToString();
                        GrdRecInsp.Rows[i].Cells[9].Value = DT.Rows[i]["P5"].ToString();
                        GrdRecInsp.Rows[i].Cells[10].Value = DT.Rows[i]["P6"].ToString();
                        GrdRecInsp.Rows[i].Cells[11].Value = DT.Rows[i]["P7"].ToString();
                        GrdRecInsp.Rows[i].Cells[12].Value = DT.Rows[i]["P8"].ToString();
                        GrdRecInsp.Rows[i].Cells[13].Value = DT.Rows[i]["P9"].ToString();
                        GrdRecInsp.Rows[i].Cells[14].Value = DT.Rows[i]["P10"].ToString();                     
                        GrdRecInsp.Rows[i].Cells[15].Value = DT.Rows[i]["Judgement"].ToString();
                        GrdRecInsp.Rows[i].Cells[16].Value = DT.Rows[i]["Remarks"].ToString();
                        GrdRecInsp.Rows[i].Cells[17].Value = DT.Rows[i]["Type"].ToString();
                        if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", DT.Rows[i]["Character"].ToString(),
                            "Specification", DT.Rows[i]["Specification"].ToString(), "ItemCode", TxtPrdCode.Text) == false)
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
        public void DisplayPartSpec(string PartNo)
        {
            try
            {
                String Type = "";
                Type = SW.SWGet_Name("MainGroup", "ViwItemDetails", "ItemCode", PartNo);
                if (Type != "SF")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet ds = new DataSet();
                    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_ItemSpecification where ItemCode ='" + PartNo + "'", con);
                    sda.Fill(ds, "Tbl_ItemSpecification");
                    int row = ds.Tables[0].Rows.Count;
                    GrdRecInsp.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdRecInsp.Rows.Add();
                        GrdRecInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characterstics"].ToString();
                        GrdRecInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                        GrdRecInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Tolerancemin"].ToString();
                        GrdRecInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["ToleranceMax"].ToString();
                        //GrdRecInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Criticality"].ToString();
                        GrdRecInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["MethodCheck"].ToString();
                        GrdRecInsp.Rows[i].Cells[17].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                        GrdRecInsp.Rows[i].Cells[0].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[1].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[2].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[3].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[4].ReadOnly = true;
                        //GrdRecInsp.Rows[i].Cells[5].ReadOnly = true;
                    }
                }
                else
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet ds = new DataSet();
                    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_FlowProcessInner where RetItemCode='" + PartNo + "'", con);
                    sda.Fill(ds, "Tbl_FlowProcessInner");
                    int row = ds.Tables[0].Rows.Count;
                    GrdRecInsp.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdRecInsp.Rows.Add();
                        GrdRecInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characters"].ToString();
                        GrdRecInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                        GrdRecInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["TolMinimum"].ToString();
                        GrdRecInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["TolMaximum"].ToString();
                        GrdRecInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
                        GrdRecInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethOfCheck"].ToString();
                        GrdRecInsp.Rows[i].Cells[17].Value = ds.Tables[0].Rows[i]["Type"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String FlagType,String EntryNo)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.PredispInspSelect("SelectHd", EntryNo, "", "", "", "", "", "");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    TxtAccYear.Text = DT.Rows[0]["Accyear"].ToString();
                    TxtEntryDate.Text = (Convert.ToDateTime(DT.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    TxtPrdCode.Text = DT.Rows[0]["PartCode"].ToString();
                    TxtCustPart.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[0]["PartCode"].ToString());
                    TxtPrdName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[0]["PartCode"].ToString());
                    //TxtFinalInspectionNo.Text = DT.Rows[0]["LotNo"].ToString();
                    TxtInvQty.Text = DT.Rows[0]["InvoiceQty"].ToString();
                    TxtLotQty.Text = DT.Rows[0]["LotQty"].ToString();
                    if (Convert.ToString(DT.Rows[0]["RevDate"]) == "")
                    {
                        TxtRevDate.Text = "";
                    }
                    else
                    {
                        TxtRevDate.Text = (Convert.ToDateTime(DT.Rows[0]["RevDate"]).ToString("dd/MM/yyyy"));
                    }                  
                    TxtCustcode.Text = DT.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = DT.Rows[0]["CustomerName"].ToString();
                    TxtInvoiceNo.Text = DT.Rows[0]["InvoiceNo"].ToString();
                    TxtInvDate.Text = (Convert.ToDateTime(DT.Rows[0]["InvoiceDate"]).ToString("dd/MM/yyyy"));
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();  
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtPreBy.Text = DT.Rows[0]["PerparedBy"].ToString();
                    txtPrepare.Text = SW.SWGet_Name("UserName", "Tbl_LoginDetails", "EmployeeCode", TxtPreBy.Text);
                    TxtFinalJobcardNo.Text = DT.Rows[0]["JobcardNo"].ToString();
                    TxtreportName.Text = DT.Rows[0]["ReportName"].ToString();
                    TxtSampQty.Text = DT.Rows[0]["SampleQty"].ToString();

                    TxtTest.Text = DT.Rows[0]["TestCertificate"].ToString();
                    if (Convert.ToString(DT.Rows[0]["TestDate"]) == "")
                    {
                        DTPTest.Text = "";
                    }
                    else
                    {
                        DTPTest.Text = (Convert.ToDateTime(DT.Rows[0]["TestDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (DT.Rows[0]["CertNo1"].ToString() == "")
                    {
                        TxtCert1.Text = "";
                    }
                    else
                    {
                        TxtCert1.Text = DT.Rows[0]["CertNo1"].ToString();
                    }
                    if (DT.Rows[0]["CertNo2"].ToString() == "")
                    {
                        TxtCert2.Text = "";
                    }
                    else
                    {
                        TxtCert2.Text = DT.Rows[0]["CertNo2"].ToString();
                    }
                    if (DT.Rows[0]["CertNo3"].ToString() == "")
                    {
                        TxtCert3.Text = "";
                    }
                    else
                    {
                        TxtCert3.Text = DT.Rows[0]["CertNo3"].ToString();
                    }
                    if (DT.Rows[0]["CertNo4"].ToString() == "")
                    {
                        TxtCert4.Text = "";
                    }
                    else
                    {
                        TxtCert4.Text = DT.Rows[0]["CertNo4"].ToString();
                    }
                    if (DT.Rows[0]["CertNo5"].ToString() == "")
                    {
                        TxtCert5.Text = "";
                    }
                    else
                    {
                        TxtCert5.Text = DT.Rows[0]["CertNo5"].ToString();
                    }
                    
                   
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            /*GrdRecp1.Rows.Clear();
            DataTable DtFill = new DataTable();
            DtFill = BL.PredispInspSelect("FillGrid", "", "", "", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = DtFill.Rows.Count;
            GrdRecp1.Rows.Clear();
            for (int i = 0; i < row; i++)
            {
                GrdRecp1.Rows.Add();
                GrdRecp1.Rows[i].Cells[0].Value = DtFill.Rows[i]["EntryNo"].ToString();
                GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                GrdRecp1.Rows[i].Cells[2].Value = DtFill.Rows[i]["PartCode"].ToString();
                GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DtFill.Rows[i]["PartCode"].ToString());

            }*/


            DataTable DtFill = new DataTable();
            DtFill = BL.PredispInspSelect("FillGrid", "", "", "", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = DtFill.Rows.Count;

            if (row > 0)
            {
                GrdRecp1.DataSource = DtFill;
                SW.SWRowHeaderNo(GrdRecp1);
            }
            else
            {
                GrdRecp1.DataSource = DtFill;
                GrdRecp1.Refresh();
            }
        }
        private void FillShow()
        {
            DataTable DtFill = new DataTable();
            DtFill = BL.PredispInspSelect("FillGridshow", "", "", "", "", "", "", "");
            int row = DtFill.Rows.Count;

            if (row > 0)
            {
                GrdRecp1.DataSource = DtFill;
                SW.SWRowHeaderNo(GrdRecp1);
            }
            else
            {
                GrdRecp1.DataSource = DtFill;
                GrdRecp1.Refresh();
            }

         /*   GrdRecp1.Rows.Clear();
            DataTable DtFill = new DataTable();
            DtFill = BL.PredispInspSelect("Fillshow", "", "", "", "", "", "", "");
            int row = DtFill.Rows.Count;
            GrdRecp1.Rows.Clear();
            for (int i = 0; i < row; i++)
            {
                GrdRecp1.Rows.Add();
                GrdRecp1.Rows[i].Cells[0].Value = DtFill.Rows[i]["EntryNo"].ToString();
                GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                GrdRecp1.Rows[i].Cells[2].Value = DtFill.Rows[i]["PartCode"].ToString();
                GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DtFill.Rows[i]["PartCode"].ToString());

            }*/
        }

        private void FillGrid1()
        {
            try
            {

                DataTable DtFill = new DataTable();
                DtFill = BL.PredispInspSelect("Process", TxtSEntryNo.Text, TxtLocCode.Text, TxtProCode.Text, TxtFrom.Text, TxtTo.Text, "", "");
                int row = DtFill.Rows.Count;
                if (row > 0)
                {
                    GrdRecp1.DataSource = DtFill;
                    SW.SWRowHeaderNo(GrdRecp1);
                }
                else
                {
                    GrdRecp1.DataSource = DtFill;
                    GrdRecp1.Refresh();
                }

               /* GrdRecp1.Rows.Clear();
                DataTable DtFill = new DataTable();
                DtFill = BL.PredispInspSelect("Process", TxtSEntryNo.Text, TxtLocCode.Text, TxtProCode.Text, TxtFrom.Text, TxtTo.Text, "", "");
                int row = DtFill.Rows.Count;
                GrdRecp1.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdRecp1.Rows.Add();
                    GrdRecp1.Rows[i].Cells[0].Value = DtFill.Rows[i]["EntryNo"].ToString();
                    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdRecp1.Rows[i].Cells[2].Value = DtFill.Rows[i]["PartCode"].ToString();
                    GrdRecp1.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DtFill.Rows[i]["PartCode"].ToString());

                }*/

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Delete")
                {
                    FlagType = "Delete";
                    DeleteTable(TxtEntryNo.Text);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        //public void ChangeRecord(String StrAction)
        //{
        //    try
        //    {
        //        String FlagType = "";
        //        if (StrAction == "Save")
        //        {
        //            FlagType = "Insert";
        //            InsertTable(FlagType);
        //        }
        //        else if (StrAction == "Update")
        //        {
        //            FlagType = "Update";
        //            InsertTable(FlagType);
        //        }
        //        else if (StrAction == "Delete")
        //        {
        //            FlagType = "Delete";
        //            InsertTable(FlagType);
        //        }
        //    }
        //    catch (Exception Ex)
        //    {
        //        MessageBox.Show(Ex.Message.ToString());
        //    }
        //}

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();                

                    GrdRecInsp.Rows.Clear();                    
                    SW.SWCntrlsClear(this);
                    DtData7.Rows.Clear();
                    GrdLot.Rows.Clear();
                    PnlUpload.Enabled = false;

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }

                    GrdRecInsp.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    ////   Dtp1.Value = DateTime.Now;                    
                    FillGrid();
                    TxtLocationCode.Focus();
                    CodeGen();
                    txtPrepare.Text = MdlAuto.StrUserName;
                    TxtPreBy.Text = MdlAuto.StrLoginEmployeeCode;
                }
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
                    if (SW.ChkRepeatData("Tbl_PredisInspHd", "EntryNo", TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
               
                if (SW.SWGridValidate(GrdRecInsp))
                {
                    if (SW.ValidateForm(this))
                    {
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
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void DeleteTable(String SerialNo)
        {
            try
            {
                DataTable ds = new DataTable();
                ds = BL.PredispInspSelect("Delete", SerialNo, "", "", "", "", "", "");
                ErrorResult = BL.checkErrorinDatatableDelete(DtInsert);
                if (ErrorResult == "No Error")
                {
                    MessageBox.Show("" + ds.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecp1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        public void DisplayDtGrnTable(String FlagType, String EntryNo)
        {
            try
            {
                DtData4 = BL.PredispInspSelect("SelectGRNInspectionEdit", EntryNo, "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecp1_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRecp1.CurrentRow.Cells["EntryNo"].Value) != "" || Convert.ToString(GrdRecp1.CurrentRow.Cells["EntryNo"].Value) != null)
                {
                    BtnDrawUpload.Enabled = true;
                    if (GrdRecp1.CurrentCell.ColumnIndex == 0)
                    {
                        //FrmCaliEntry_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtEntryNo.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["EntryNo"].Value);
                       // TxtEntryDate.Text = Convert.ToDateTime(SW.SWGet_Name("EntDate", "Tbl_CaliEntry", "EntryNo", TxtEntryNo.Text)).ToString("dd/MM/yyyy");
                        string sp = (Convert.ToString(GrdRecp1.CurrentRow.Cells["EntryNo"].Value));
                        string[] sps;

                        sps = sp.Split("/".ToCharArray());
                        TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 7, 7);
                        // TxtInc.Text = Convert.ToInt32(TxtEntryNo.Text).ToString();
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable("SelectHd",sp);
                        DisplayDtTable("SelectDt",sp);
                        DisplayDtBinTable("SelectInspectionDetails",sp);
                        DisplayDtGrnTable("SelectGRNInspectionEdit", sp);
                        tbFin.SelectedTab = Add;
                        TxtEntryNo.Focus();
                    }
                    else if (GrdRecp1.CurrentCell.ColumnIndex == 1)
                    {
                        //FrmCaliEntry_Activated("", e);
                        StrAction = "Delete";
                        TxtEntryNo.Text = Convert.ToString(GrdRecp1.CurrentRow.Cells["EntryNo"].Value);
                        //if (MdlAuto.StrDelete == "1")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            TxtSEntryNo.Clear();
                            FillGrid();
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

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InvoiceNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                    Callsearch("InvoiceNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("InvoiceNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
                e.Handled = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                    FrmV.Show(this);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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

        private void TxtRevDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtRevDate);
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRevDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPreDispatchInspection_Load(object sender, EventArgs e)
        {
            try
            {


                ////     Dtp1.Value = DateTime.Now;
                SW.SWGridColor(GrdRecInsp);
                SW.SWGridColor(GrdRecp1);
               

                SW.SWRowHeaderNo(GrdRecInsp);
                SW.SWRowHeaderNo(GrdRecp1);
              
                

                SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");


                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }

                SW.SWFormButtonStatus(this, "");
                CodeGen();
               // FillGrid();

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                DataSet DS = new DataSet();
                DS = BL.Qualitysettingscreen("Select", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["CustomerBasedReport"]) == "Yes")
                    {
                        LblPreportName.Visible = true;
                        TxtreportName.Visible = true;
                    }
                    else
                    {
                        LblPreportName.Visible = false;
                        TxtreportName.Visible = false;
                    }
                }
                else
                {
                    LblPreportName.Visible = false;
                    TxtreportName.Visible = false;
                }
                txtPrepare.Text = MdlAuto.StrUserName;
                TxtPreBy.Text = MdlAuto.StrLoginEmployeeCode;
                FlexScGrnInp.Rows.Count = 1;


                DtData7.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("InspNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("JobcardNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData7.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData7.Columns.Add(new DataColumn("InspDt", typeof(string)));


                DtData4.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ScInspNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("JobcardNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData4.Columns.Add(new DataColumn("RecQty", typeof(double)));
                DtData4.Columns.Add(new DataColumn("SINo", typeof(int)));

              
                

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tbFin_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbFin.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                   

                  
                    GrdRecInsp.Rows.Clear();
                    DtData7.Rows.Clear();
                    GrdLot.Rows.Clear();

                    SW.SWCntrlsClear(this);

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }

                    StrAction = "Save";
                    
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Pre Dispatch Inspection");
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    txtPrepare.Text = MdlAuto.StrUserName;
                    TxtPreBy.Text = MdlAuto.StrLoginEmployeeCode;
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
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        DtData1.Rows.Clear();
                        DtData7.Rows.Clear();
                        GrdLot.Rows.Clear();

                     
                        GrdRecInsp.Rows.Clear();
                       

                        SW.SWCntrlsClear(this);
                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        FillGrid();
                        CodeGen();
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                        }
                        txtPrepare.Text = MdlAuto.StrUserName;
                        TxtPreBy.Text = MdlAuto.StrLoginEmployeeCode;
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

        private void TxtLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("SEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SPartCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SPartCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("SPartCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
                e.Handled = true;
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
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtSEntryNo.Clear();
            TxtProCode.Clear();
            TxtProName.Clear();
            FillShow();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void GrdRecp1_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                //LblSDate.Visible = false;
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
                //LblSDate.Visible = false;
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
            if (TxtFrom.Text != "")
            {
                if (Convert.ToDateTime(TxtFrom.Text) > SW.SWDateNow())
                {
                    MessageBox.Show("Date should not be greater then current date", CompanyName);
                    TxtFrom.Clear();

                    return;
                }
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                //LblSDate.Visible = false;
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblSDate.Visible = false;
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

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLotQty_TextChanged(object sender, EventArgs e)
        {
            //if (TxtInvQty.Text != "" && TxtLotQty.Text != "")
            //{
            //   if (Convert.ToDouble(TxtInvQty.Text) < Convert.ToDouble(TxtLotQty.Text))
            //    {
            //        MessageBox.Show("Invoice Qty Should Not Gtreater than Lot Qty");
            //        TxtLotQty.Text = "0.00";
            //        return;
            //    }
            //}
        }

        private void TxtLotQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtLotQty.Text), e);
        }

        private void TxtLotNo_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("JobcardNo");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
            //    FrmV.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLotNo_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("JobcardNo");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    Callsearch("JobcardNo");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdLot_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdLot.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("JobcardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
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

        private void GrdLot_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLot, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdLot.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("JobcardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                        FrmV.Show(this);
                    }                   
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdLot.RowCount > 1)
                    {
                        SW.STRowDelete(GrdLot);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdLot.Rows.Insert(GrdLot.CurrentRow.Index, DataGrid);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLot_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdLot.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("JobcardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                        FrmV.Show(this);
                    }
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerData(DataTable DataTab, String st, string RetCode)
        {

            bool ChkInnerData = false;

            if (TxtInvQty.Text != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData7")
                {
                    GrdLot.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData7.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text) & (DtData7.Rows[inti]["ItemCode"].ToString() == RetCode)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }
        private void FillLotGrid(DataTable DataTab7, string st)
        {
            try
            {
                if (TxtLotQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab7.ToString();
                    if (st == "DtData7")
                    {
                        GrdLot.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab7.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData7.Rows[intj - 1]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text) && (DtData7.Rows[inti]["ItemCode"].ToString() == TxtPrdCode.Text))
                            //if ((DtData7.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdLot.Rows.Add();
                                GrdLot.Rows[intr].Cells[0].Value = DataTab7.Rows[inti]["InspNo"].ToString();
                                GrdLot.Rows[intr].Cells[1].Value = DataTab7.Rows[inti]["JobcardNo"].ToString();
                                GrdLot.Rows[intr].Cells[2].Value = DataTab7.Rows[inti]["Qty"].ToString();
                                GrdLot.Rows[intr].Cells[3].Value = DataTab7.Rows[inti]["InspDt"].ToString();
                                intr = intr + 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdLot);
                        
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LotNoRequired()
        {

           
            PnlLot.Visible = true;
            PnlLot.BringToFront();
            TxtFinalEntryNo.Text =TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            TxtInspInvoiceNo.Text = TxtInvoiceNo.Text;
            TxtInspItemCode.Text = TxtPrdCode.Text;
            TxtFinalJobcardNo.Text = TxtInvoiceJobcardNo.Text;
            TxtInspQty.Text = TxtLotQty.Text;
           
            if (ChkInnerData(DtData7, "DtData7", TxtInspItemCode.Text) == true)
            {
                FillLotGrid(DtData7, "DtData7");
            }
            
        }

        private void BtnLotNoRequired_Click(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdLot);
            if (TxtInvQty.Text != "" && TxtLotQty.Text != "")
            {
                if (Convert.ToDouble(TxtInvQty.Text) < Convert.ToDouble(TxtLotQty.Text))
                {
                    MessageBox.Show("Invoice Qty Should Not Gtreater than Final Inspection Qty");
                    TxtLotQty.Text = "0.00";
                    return;
                }
            }
            if (TxtLotQty.Text != "")
            {
                LotNoRequired();
            }
            else
            {
                MessageBox.Show("Invoice Quantity should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            
        }
        private void InnerDataDelLot(DataTable DT1)
        {
            try
            {
                string InvNo = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData7.Rows[j - 1]["EntryNo"].ToString() == InvNo && DtData7.Rows[j - 1]["ItemCode"].ToString() == TxtPrdCode.Text))                       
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
        public void ReadLotTable()
        {
            if (SW.SWGridValidate(GrdLot))
            {
                InnerDataDelLot(DtData7);
                for (int i = 0; i < GrdLot.RowCount - 1; i++)
                {

                    DRow7 = DtData7.NewRow();
                    DRow7["EntryNo"] = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
                    DRow7["InvoiceNo"] = TxtInspInvoiceNo.Text;
                    DRow7["InspNo"] = Convert.ToString(GrdLot.Rows[i].Cells[0].Value);
                    DRow7["ItemCode"] = TxtInspItemCode.Text;
                    DRow7["JobcardNo"] = Convert.ToString(GrdLot.Rows[i].Cells[1].Value);                   
                    DRow7["Qty"] = Convert.ToDouble(GrdLot.Rows[i].Cells[2].Value);
                    DRow7["SINo"] =i + 1;// Convert.ToInt32(GrdLot.CurrentCell.RowIndex + 1);
                    DRow7["InspDt"] = Convert.ToString(GrdLot.Rows[i].Cells[3].Value);
                    txtLottotal.Text = TxtLotQty.Text;
                    DtData7.Rows.Add(DRow7);
                 
                }               
                SW.SWRowHeaderNo(GrdLot);

            }
            else
            {
                return;
            }
            //DataRow[] dr = DtData7.Select("(Qty) = MAX((Qty))");

            //String a = dr[0][1].ToString();


            var maxRow = DtData7.Select("Qty = MAX(Qty)");
            DataView view = new DataView(DtData7);

            view.RowFilter = "Qty=Max(Qty)";
            DataTable dt = new DataTable();
            dt = view.ToTable();
            String inspectionNo = Convert.ToString(dt.Rows[0]["InspNo"]);

             //DataTable dttest = new DataTable();
             //dttest = DS.Tables[0];
             //DataView dv = new DataView(dttest);
             //dv.RowFilter = "PartNo='BO-CS0009-AA'";
             //string a = SW.SWGet_Name("InspNo","DtData7", "Qty", maxRow);


            //int minAccountLevel = int.MaxValue;
            //int maxAccountLevel = int.MinValue;
            //foreach (DataRow dr in DtData7.Rows)
            //{
            //    int accountLevel = dr.Field<int>("Qty");
            //    minAccountLevel = Math.Min(minAccountLevel, accountLevel);
            //    maxAccountLevel = Math.Max(maxAccountLevel, accountLevel);
            //}

          
            //for (int i = 0; i < GrdLot.RowCount - 1; i++)
            //{
            //    double dblQty=0.0;

            //    dblQty = Convert.ToDouble(GrdLot.Rows[i].Cells[2].Value);
            //}
            if (MdlAuto.CompanyName == "Umaa Engineers" || MdlAuto.CompanyName == "TEKNOVATE PLASTICS Pvt Ltd.")
            {
                DisplayFinalParaMeter(inspectionNo);
                MinMaxValid();
            }


        }


        public void DisplayFinalParaMeter(string inspectionNo)
        {

            DataTable DT = new DataTable();
            DT = BL.PredispInspSelect("FinalParameter", inspectionNo, "", "", "", "", "", "");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                GrdRecInsp.Rows.Clear();
               
                for (int i = 0; i < row; i++)
                {
                    GrdRecInsp.Rows.Add();
                    GrdRecInsp.Rows[i].Cells[0].Value = DT.Rows[i]["Character"].ToString();
                    GrdRecInsp.Rows[i].Cells[1].Value = DT.Rows[i]["Specification"].ToString();
                    GrdRecInsp.Rows[i].Cells[2].Value = DT.Rows[i]["Tolerancemin"].ToString();
                    GrdRecInsp.Rows[i].Cells[3].Value = DT.Rows[i]["Tolerancemax"].ToString();
                    GrdRecInsp.Rows[i].Cells[4].Value = DT.Rows[i]["Method"].ToString();
                    GrdRecInsp.Rows[i].Cells[5].Value = DT.Rows[i]["P1"].ToString();
                    GrdRecInsp.Rows[i].Cells[6].Value = DT.Rows[i]["P2"].ToString();
                    GrdRecInsp.Rows[i].Cells[7].Value = DT.Rows[i]["P3"].ToString();
                    GrdRecInsp.Rows[i].Cells[8].Value = DT.Rows[i]["P4"].ToString();
                    GrdRecInsp.Rows[i].Cells[9].Value = DT.Rows[i]["P5"].ToString();
                    GrdRecInsp.Rows[i].Cells[16].Value = DT.Rows[i]["Remarks"].ToString();
                 
                        GrdRecInsp.Rows[i].Cells[5].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[6].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[7].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[8].ReadOnly = true;
                        GrdRecInsp.Rows[i].Cells[9].ReadOnly = true;
                   
                    }
                }

            SW.SWRowHeaderNo(GrdRecInsp);
        }

        private void btnLotOk_Click(object sender, EventArgs e)
        {
            if (txtLottotal.Text == "")
            {
                txtLottotal.Text = "0";
            }
            if ((Convert.ToDouble(TxtInspQty.Text) != Convert.ToDouble(txtLottotal.Text)))
            {
                MessageBox.Show("Advised Qty and Total Qty Not equal ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //GrdInnGRN.Rows.Clear();
                return;
            }
            InnerDataDelLot(DtData7);
            ReadLotTable();
            PnlLot.Visible = false;
        }

        private void GrdLot_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            LotQty();
        }

        private void GrdLot_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            LotQty();
        }

        private void btnLotCancel_Click(object sender, EventArgs e)
        {
            GrdLot.Rows.Clear();
            PnlLot.Visible = false;
            PnlLot.SendToBack();
        }

        private void TxtreportName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Report");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
            FrmV.Show(this);
        }

        private void TxtreportName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Report");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtreportName_KeyPress(object sender, KeyPressEventArgs e)
        {
            Callsearch("Report");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
            FrmV.Show(this);
            e.Handled = true;
        }

        private void GrdRecInsp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            MinMaxValid();
        }
        private bool IsDouble(String value)
        {
            Double number1;
            return Double.TryParse(value, out number1);
        }

        private void MinMaxValid()
        {
            try
            {
                Double TolMin = 0.00, TolMax = 0.00, Min = 0.00, Max = 0.00;
                for (int i = 0; i < GrdRecInsp.RowCount - 1; i++)
                {
                    bool No;
                    for (int j = 5; j < 15; j++)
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecInsp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            MinMaxValid();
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

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtCert1.Text != "")
            {
                String Path = Convert.ToString(TxtCert1.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + '-' + TxtAccYear.Text + "-1");
                FileCopy(Path, item);
                TxtCert1.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert2.Text != "")
            {
                String Path = Convert.ToString(TxtCert2.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + '-' + TxtAccYear.Text + "-2");
                FileCopy(Path, item);
                TxtCert2.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert3.Text != "")
            {
                String Path = Convert.ToString(TxtCert3.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + '-' + TxtAccYear.Text + "-3");
                FileCopy(Path, item);
                TxtCert3.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert4.Text != "")
            {

                String Path = Convert.ToString(TxtCert4.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + '-' + TxtAccYear.Text + "-4");
                FileCopy(Path, item);
                TxtCert4.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert5.Text != "")
            {
                String Path = Convert.ToString(TxtCert5.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + '-' + TxtAccYear.Text + "-5");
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

        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnBrowse4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnBrowse5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
            {
                if (Convert.ToString(TxtCert1.Text) != "")
                {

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

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnPreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnPreview4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnPreview5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEntryNo.Text) != "")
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

        private void BtnDrawUpload_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = true;
            PnlUpload.BringToFront();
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
                                       string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Pre Dispatch Inspection";

                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;

                                       string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Pre Dispatch Inspection\\" + fileName + "." + sps.Last();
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
                                   string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Pre Dispatch Inspection";

                                   string sourceFile = System.IO.Path.Combine(sourcePath);
                                   UplodeFile = System.IO.Path.Combine(sourcePath);
                                   string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                   if (!System.IO.Directory.Exists(targetPath))
                                   {
                                       System.IO.Directory.CreateDirectory(targetPath);
                                   }
                                   UplodeFile = destFile;

                                   string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Pre Dispatch Inspection\\" + fileName + "." + sps.Last();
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
        private void FillInnerGridSpec(DataTable DataTab, String st)
        {
            int CurrentRow = FlexScGrnInp.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData4")
            {
                FlexScGrnInp.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;

                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData4.Rows[inti]["JobcardNo"].ToString() == (TxtJob.Text)))
                    {
                        FlexScGrnInp.Rows.Count += 1;
                        FlexScGrnInp[FlexScGrnInp.Rows.Count - 1, 1] = DataTab.Rows[inti]["GrnNo"].ToString();
                        FlexScGrnInp[FlexScGrnInp.Rows.Count - 1, 2] = DataTab.Rows[inti]["ScInspNo"].ToString();
                        FlexScGrnInp[FlexScGrnInp.Rows.Count - 1, 3] = DataTab.Rows[inti]["Qty"].ToString();
                        FlexScGrnInp[FlexScGrnInp.Rows.Count - 1, 4] = DataTab.Rows[inti]["RecQty"].ToString();
                        intr += 1;
                    }
                    SW.SWRowHeaderNocomp(FlexScGrnInp);
                }
             
            }

        }

        private void GrdLot_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdLot.CurrentCell.ColumnIndex == 4)
            {
                PalScgrn.Visible = true;
                PalScgrn.BringToFront();
                string Qty=Convert.ToString(GrdLot.CurrentRow.Cells[2].Value);
                Txtinqty.Text = Convert.ToString(GrdLot.CurrentRow.Cells[2].Value);
                TxtJob.Text = Convert.ToString(GrdLot.CurrentRow.Cells[1].Value);
                if (FlexScGrnInp.Rows.Count == 1)
                {
                    FlexScGrnInp.Rows.Count = 1;
                    FlexScGrnInp.Rows.Count = 2;
                }
                if (DtData4.Rows.Count >= 1)
                {
                    FillInnerGridSpec(DtData4, "DtData4");
                    if (FlexScGrnInp.Rows.Count == 1)
                    {
                        FlexScGrnInp.Rows.Count = 1;
                        FlexScGrnInp.Rows.Count = 2;
                    }
                }

            }
        }

        private void FlexScGrnInp_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Description");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
            FrmV.ShowDialog(this);      
        }

        private void FlexScGrnInp_KeyDown(object sender, KeyEventArgs e)
        {
            int SelectedRow = FlexScGrnInp.Row;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexScGrnInp, FlexScGrnInp.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F1)
            {
                if (FlexScGrnInp.ColSel == 1)
                {
                    Callsearch("Description");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PreDispatchInspection");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexScGrnInp.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexScGrnInp);
                    SW.SWRowHeaderNocomp(FlexScGrnInp);
                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexScGrnInp);
                SW.SWRowHeaderNocomp(FlexScGrnInp);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexScGrnInp, FlexScGrnInp.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexScGrnInp);
            }
        }

        private void FlexScGrnInp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (FlexScGrnInp.ColSel == 1)
                    {
                        Callsearch("Description");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PreDispatchInspection");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlexScGrnInp.RowSel;
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Jobcard =TxtJob.Text;

                        if ((DtData4.Rows[j - 1]["JobcardNo"].ToString() == Jobcard))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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
        private void button1_Click(object sender, EventArgs e)
        {
            if (txtqy.Text == "")
            {
                txtqy.Text = "0";
            }
            if ((Convert.ToDouble(Txtinqty.Text) != Convert.ToDouble(txtqy.Text)))
            {
                MessageBox.Show("Advised Qty and Total Qty Not equal ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //GrdInnGRN.Rows.Clear();
                return;
            }
            InnerDataDel1(DtData4);
            for (int j = 1; j < FlexScGrnInp.Rows.Count; j++)
            {
                if (Convert.ToDouble(FlexScGrnInp[j, 4]) > 0)
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["GrnNo"] = Convert.ToString(FlexScGrnInp[j, 1]);
                    DRow4["ScInspNo"] = Convert.ToString(FlexScGrnInp[j, 2]);
                    DRow4["JobcardNo"] = TxtJob.Text;
                    DRow4["Qty"] = Convert.ToString(FlexScGrnInp[j, 3]);
                    DRow4["RecQty"] = Convert.ToString(FlexScGrnInp[j, 4]);
                    DRow4["SINO"] = Convert.ToInt32(j);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }
            PalScgrn.Visible = false;
            PalScgrn.SendToBack();
            PnlLot.Visible = true;

        }

        private void button2_Click(object sender, EventArgs e)
        {
            PalScgrn.Visible = false;
            FlexScGrnInp.Rows.Count = 1;
            PalScgrn.SendToBack();
        }

        private void FlexScGrnInp_LeaveCell(object sender, EventArgs e)
        {
            double LotAdvQty = 0.00, LotTotQty = 0.00, LotQuantity = 0.00, LotQuantity1 = 0.00;
            if (FlexScGrnInp.ColSel == 4)
            {
                for (int j = 1; j < FlexScGrnInp.Rows.Count; j++)
                {

                    LotQuantity = Convert.ToDouble(FlexScGrnInp[j, 4]);
                    LotQuantity1 = LotQuantity1 + LotQuantity;

                }
            }
            txtqy.Text = LotQuantity1.ToString();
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
            dt = BL.PredispInspSelect("FillGridshow", "", "", "", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }
    }
}
