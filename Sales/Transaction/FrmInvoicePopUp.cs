using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{

    public partial class FrmInvoicePopUp : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        String WoNo = "";
        Blayer BL = new Blayer();
        public FrmInvoicePopUp()
        {
            InitializeComponent();
        }

        private void FrmInvoicePopUp_Load(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectWoPendingListforinvoice("", "LoadPendingWono");
            if (Dt.Rows.Count > 0)
            {
                FlxInvoice.DataSource = null;
                FlxInvoice.DataSource = Dt;
                SW.SWRowHeaderNocomp(FlxInvoice);
                FlxInvoice.AutoSizeCols();
                FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Color.DarkGray);
                //FlxInvoice.ColumnCollection[FlxInvoice.Cols].Style = Border3DStyle.Raised;
                FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpCustomFormat, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Border3DStyle.Raised);
            }
            else
            {
                FlxInvoice.DataSource = null;
                FlxInvoice.Rows = 1;
            }
        }

        private void FlxInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                int selectrow = FlxInvoice.Row;
                WoNo = Convert.ToString(FlxInvoice[selectrow, 1]);
                if (WoNo != "")
                {
                    FlxInvoice.SendToBack();
                    PnlDespatchCheckList.BringToFront();
                    DataTable DTWo = new DataTable();
                    DTWo = BL.SelectWoPendingListforinvoice(WoNo, "WoDetails");
                    if (DTWo.Rows.Count > 0)
                    {
                        FlxDespatch.DataSource = null;
                        FlxDespatch.DataSource = DTWo;
                        SW.SWRowHeaderNocomp(FlxDespatch);
                        FlxDespatch.AutoSizeCols();
                        FlxDespatch.AllowEditing = true;
                        FlxDespatch.set_ColDataType(FlxDespatch.Cols - 1, typeof(bool));
                        for (int i = 0; i < FlxDespatch.Cols; i++)
                        {
                            if (i == FlxDespatch.Cols - 1)
                            {
                                FlxDespatch.ColumnCollection[FlxDespatch.Cols - 1].AllowEditing = true;
                            }
                            else
                            {
                                FlxDespatch.ColumnCollection[FlxDespatch.Cols - 1].AllowEditing = false;
                            }
                        }
                    }
                }
            }
            else if (e.KeyCode == Keys.Back)
            {
                FlxInvoice.BringToFront();
                PnlDespatchCheckList.SendToBack();
                DataTable Dt = new DataTable();
                Dt = BL.SelectWoPendingListforinvoice("", "LoadPendingWono");
                if (Dt.Rows.Count > 0)
                {
                    FlxInvoice.DataSource = null;
                    FlxInvoice.DataSource = Dt;
                    SW.SWRowHeaderNocomp(FlxInvoice);
                    FlxInvoice.AutoSizeCols();
                    FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Color.DarkGray);
                    //FlxInvoice.ColumnCollection[FlxInvoice.Cols].Style = Border3DStyle.Raised;
                    FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpCustomFormat, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Border3DStyle.Raised);
                }
                else
                {
                    FlxInvoice.DataSource = null;
                    FlxInvoice.Rows = 1;
                }
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            FlxInvoice.BringToFront();
            PnlDespatchCheckList.SendToBack();
            DataTable Dt = new DataTable();
            Dt = BL.SelectWoPendingListforinvoice("", "LoadPendingWono");
            if (Dt.Rows.Count > 0)
            {
                FlxInvoice.DataSource = null;
                FlxInvoice.DataSource = Dt;
                SW.SWRowHeaderNocomp(FlxInvoice);
                FlxInvoice.AutoSizeCols();
                FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Color.DarkGray);
                //FlxInvoice.ColumnCollection[FlxInvoice.Cols].Style = Border3DStyle.Raised;
                FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpCustomFormat, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Border3DStyle.Raised);
            }
            else
            {
                FlxInvoice.DataSource = null;
                FlxInvoice.Rows = 1;
            }

            String WoType = SW.SWGet_Name("TypeofMode", "Tbl_CustPo1Hd", "WoNo", WoNo);

            if (WoType == "Domestic")
            {
                frmInvoiceGST PopPurchesBillEntry = new frmInvoiceGST();
                PopPurchesBillEntry.Show();
                PopPurchesBillEntry.invoiceautoFillHd(WoNo);
                PopPurchesBillEntry.Autogen(WoNo);
            }
            else if (WoType == "Export")
            {
                FrmExportInvoice EX = new FrmExportInvoice();
                EX.Show();
                EX.DisplayHeaderAutoFill(WoNo);
                EX.DisplayAutoFillDT(WoNo);
            }
        }

        private void FlxDespatch_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Back)
            {
                FlxInvoice.BringToFront();
                PnlDespatchCheckList.SendToBack();
                DataTable Dt = new DataTable();
                Dt = BL.SelectWoPendingListforinvoice("", "LoadPendingWono");
                if (Dt.Rows.Count > 0)
                {
                    FlxInvoice.DataSource = null;
                    FlxInvoice.DataSource = Dt;
                    SW.SWRowHeaderNocomp(FlxInvoice);
                    FlxInvoice.AutoSizeCols();
                    FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Color.DarkGray);
                    //FlxInvoice.ColumnCollection[FlxInvoice.Cols].Style = Border3DStyle.Raised;
                    FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpCustomFormat, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Border3DStyle.Raised);
                }
                else
                {
                    FlxInvoice.DataSource = null;
                    FlxInvoice.Rows = 1;
                }
            }
        }

        private void FlxInvoice_Click(object sender, EventArgs e)
        {
            FlxInvoice.BringToFront();
            PnlDespatchCheckList.SendToBack();
            DataTable Dt = new DataTable();
            Dt = BL.SelectWoPendingListforinvoice("", "LoadPendingWono");
            if (Dt.Rows.Count > 0)
            {
                FlxInvoice.DataSource = null;
                FlxInvoice.DataSource = Dt;
                SW.SWRowHeaderNocomp(FlxInvoice);
                FlxInvoice.AutoSizeCols();
                FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Color.DarkGray);
                //FlxInvoice.ColumnCollection[FlxInvoice.Cols].Style = Border3DStyle.Raised;
                FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpCustomFormat, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Border3DStyle.Raised);
            }
            else
            {
                FlxInvoice.DataSource = null;
                FlxInvoice.Rows = 1;
            }

            if (Dt.Rows.Count > 0)
            {
                int SelectedRow = FlxInvoice.Row;
                if (Convert.ToString(FlxInvoice[SelectedRow, FlxInvoice.Cols - 1]) == "Click")
                {
                    if (Convert.ToString(FlxInvoice[SelectedRow, 1]) != "")
                    {
                        ShowReport(Convert.ToString(FlxInvoice[SelectedRow, 1]));
                    }
                }
            }
            
        }
        private void ReportAssign(string ReportVar, string TbName, string RptName, string KeyFld, string KeyFldDescription, string RptName1, string KeyName, string KeyNameDescription, int KeyType, string DateFld,
    int OptDt, int OptBas, int DiffRpt, string BaseFld, string BaseDescription, string BaseName, string BaseNamedescription, int BaseType, string Rpttitle, int OptBet)
        {
            MdlAuto.StrReportVar = ReportVar;
            MdlAuto.StrTbName = TbName;
            MdlAuto.StrRptName = RptName;
            MdlAuto.StrRptName1 = RptName1;
            MdlAuto.StrKeyFld = KeyFld;
            MdlAuto.StrKeyFldDescription = KeyFldDescription;
            MdlAuto.StrKeyName = KeyName;
            MdlAuto.StrKeyNameDescription = KeyNameDescription;
            MdlAuto.intKeyType = KeyType;
            MdlAuto.StrDateFld = DateFld;
            MdlAuto.intOptDt = OptDt;
            MdlAuto.intOptBas = OptBas;
            MdlAuto.intDiffRpt = DiffRpt;
            MdlAuto.strBaseFld = BaseFld;
            MdlAuto.strBaseDescription = BaseDescription;
            MdlAuto.strBaseName = BaseName;
            MdlAuto.strBaseNamedescription = BaseNamedescription;
            MdlAuto.intBaseType = BaseType;
            MdlAuto.Strtitle = Rpttitle;
            MdlAuto.intOptBet = OptBet;
        }

        private void ShowReport(String WoNo)
        {
            String JobcardNo = "";
            String InspecNo = "";

            //if (BtnSubmit.Text == "&Submit")
            //{
            //    InspecNo = TxtLocationCode.Text + TxtInsNo.Text + "/" + TxtAccYear.Text;
            //}

            //if (BtnSubmit.Text == "&Update")
            //{
            JobcardNo = WoNo;
            string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", JobcardNo.ToString());
            DataTable Dtinsp = new DataTable();
            Dtinsp = BL.GETSUPPINSPDelete("SelectINSpection", GRNNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            int row1 = Dtinsp.Rows.Count;
            if (row1 > 0)
            {
                InspecNo = Dtinsp.Rows[0]["InspNo"].ToString();
            }

            //}


            if (JobcardNo != "")
            {
               

                FrmRepNew RepNew = new FrmRepNew();
                 /*
                ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                FrmRptView frmrep1 = new FrmRptView("Reports//MB.rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep1.Show();


                GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", Convert.ToString(JobcardNo));
                DataTable DtFill = new DataTable();
                DtFill = BL.GETSUPPINSPDelete("SelectMgrnInvoice", GRNNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                int row = DtFill.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {

                        if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                        }


                    }
                }


                ReportAssign("WeldSeam", "Tbl_productionStatus", "Reports\\WeldSeam.rpt", "Workorderno", "Work Order No", "Reports\\WeldSeam.rpt", "", " ", 0, "", 0, 0, 0, "", "", "Itemcode", "Item Code", 0, "Wield Seam Ray Testing Report", 1);
                //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                frmrep1 = new FrmRptView("Reports//WeldSeam.rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep1.Show();


                ReportAssign("DyePenetrant", "Tbl_productionStatus", "Reports\\ASTM-SS321.rpt", "Workorderno", "Work Order No", "Reports\\ASTM-SS321.rpt", "", " ", 0, "", 0, 0, 0, "", "", "Itemcode", "Item Code", 0, "Dye Penetrant Detection Report", 1);
                //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                frmrep1 = new FrmRptView("Reports//ASTM-SS321.rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep1.Show();


                FrmLeakageReport RepNew1 = new FrmLeakageReport();
                RepNew1.ShowData(JobcardNo);

                FrmLeakageReport RepNew3 = new FrmLeakageReport();
                RepNew3.ShowData1(JobcardNo);



                ReportAssign("MB FinalReport", "Tbl_FinalInspjob", "Reports\\MBFinalReport.rpt", "JobCardNo", "Work Order No", "Reports\\MBFinalReport.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Final Dimension", 1);
                RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                frmrep1 = new FrmRptView("Reports//MBFinalReport.rpt", RepNew.strFormula, "all", "", "", 0, "");
                frmrep1.Show();

                String Invoice = JobcardNo;
                string INSPNO = SW.SWGet_Name("InspNo", "Tbl_FinalInspjob", "JobCardNo", Invoice.ToString());
                DtFill = new DataTable();
                DtFill = BL.GETSUPPINSPDelete("SelectMgrnFinal", INSPNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                row = DtFill.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {

                        if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                        }
                        if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                        {
                            System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                        }


                    }





                    ReportAssign("MB SCReport", "viwbelscjob", "Reports\\MBFinalSCReport.rpt", "JobCardNo", "Work Order No", "Reports\\MBFinalSCReport.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "SC Dimension", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                    frmrep1 = new FrmRptView("Reports//MBFinalSCReport.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();


                    Invoice = JobcardNo;
                    INSPNO = SW.SWGet_Name("InspNo", "viwbelscjob", "JobCardNo", Invoice.ToString());
                    DtFill = new DataTable();
                    DtFill = BL.GETSUPPINSPDelete("SelectMgrnSC", INSPNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                    row = DtFill.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {

                            if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                            }


                        }
                    }
                    */

                    ReportAssign("RawMaterialInsp(TestReport)", "ViwBellowsGrn", "Reports\\TestReport(SuppInsp).rpt", "InspNo", "Work Order No", "Reports\\TestReport(SuppInsp).rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "RawMaterialInsp(TestReport)", 1);
                    //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + InspecNo + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//TestReport(SuppInsp).rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();


                    //String Invoice = TxtTermsType.Text;
                    //string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", Invoice.ToString());
                    DataTable DtFill = new DataTable();
                    DtFill = BL.GETSUPPINSPDelete("SelectMgrnInvoice", InspecNo, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                    int row = DtFill.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {

                            if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                            }
                            if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                            {
                                System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                            }


                        }
                    }



                    //FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("DyePenetrantExam", "ViwDyePenetrantRpt", "Reports\\DyePene.rpt", "JobCardNo", "Work Order No", "Reports\\DyePene.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                    FrmRptView frmrep2 = new FrmRptView("Reports//DyePene.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep2.Show();


                    // FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("HeliumTestReport", "ViwHeliumRpt", "Reports\\LeakTest.rpt", "JobCardNo", "Work Order No", "Reports\\LeakTest.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                    FrmRptView frmrep3 = new FrmRptView("Reports//LeakTest.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep3.Show();

                    // FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("SpringRateReport", "ViwSpringRateRpt", "Reports\\StringRate.rpt", "JobCardNo", "Work Order No", "Reports\\StringRate.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + JobcardNo + "')";
                    FrmRptView frmrep4 = new FrmRptView("Reports//StringRate.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep4.Show();
                }
            }
        }
    
}
