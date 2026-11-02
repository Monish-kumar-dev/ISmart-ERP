using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Reflection;
using System.Resources;

namespace SWOT_MFG
{
    public partial class FrmBellowsReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private static string CustCode = "";

        private string CustomerCode = "";
        public FrmBellowsReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtTermsType.Focus();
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {            
                case "Terms":
                    string str2 = "select Distinct a.CustomerCode,b.CustomerName from Tbl_internalworkorder a  inner join Tbl_CustomerHt b on a.CustomerCode=b.CustomerCode Where 1=1";
                        if (TxtTermsType.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.InternalWono=" + "'" + TxtTermsType.Text + "'";
                        }
                        SW.SWComSearch(str2, "Terms", " a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Terms", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "WoOrderNo":
                    string str = "select Distinct a.InternalWono from Tbl_internalworkorder a  inner join Tbl_CustomerHt b on a.CustomerCode=b.CustomerCode Where 1=1";
                    if (TxtCustomer.Text != "")
                        {
                            str = str + "and" + " " + "a.CustomerCode=" + "'" + TxtCustomer.Text + "'";
                        }
                    SW.SWComSearch(str, "WoOrderNo", " a.InternalWono", "", this, "where", "Internal Wono", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select distinct InternalWono from Tbl_internalworkorder", "WoOrderNo", "InternalWono", "", this, "", "Internal Wono", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Terms":
                    TxtCustomer.Text = FrmView.listvar;
                    TxtCustomerName.Text = FrmView.ListSubVar;

                       DataTable DtTesting = new DataTable();
                       DtTesting = BL.SelectCustomerMaster(CmpCustomer.Text, "FillReportName", "", "","");
                       int row = DtTesting.Rows.Count;
                        FlxGrdCustItemMap.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                FlxGrdCustItemMap.Rows.Add();
                                FlxGrdCustItemMap[FlxGrdCustItemMap.Rows.Count - 1, 1] = Convert.ToString(DtTesting.Rows[i]["ReportName"]);
                            }
                            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                        }
                    break;
                case "WoOrderNo":
                    TxtTermsType.Text = FrmView.listvar;
                    if (TxtCustomer.Text == "")
                    {
                        TxtCustomer.Text = SW.SWGet_Name("CustomerCode", "Tbl_internalworkorder", "InternalWono", FrmView.listvar);
                        TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustomer.Text);
                    }
                   // TxtCustomerName.Text = FrmView.ListSubVar;

                    
                    break;
            }
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Quality", "Bellows Report");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtTermsType.Focus();
                dt = BL.SelectTerms("", "Default", "", "","","");
               
            }
        }
        private void FrmTermsCondition_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Quality", "Bellows Report");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmTermsCondition_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Quality", "Bellows Report");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FlxGrdCustItemMap.Rows.Count = 2;
            SW.SWFormColor(this);
        }

        private void FrmTermsCondition_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void TxtCustomer_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Terms");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BellowsReport");
            FrmV.ShowDialog(this);
        }

        private void TxtCustomer_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Terms");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BellowsReport");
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

        private void TxtCustomer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Terms");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BellowsReport");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtTermsType_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("WoOrderNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BellowsReport");
            FrmV.ShowDialog(this);
        }

        private void TxtTermsType_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("WoOrderNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BellowsReport");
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

        private void TxtTermsType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("WoOrderNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BellowsReport");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void CmpCustomer_SelectedIndexChanged(object sender, EventArgs e)
        {
            DataTable DtTestingnew = new DataTable();
            DtTestingnew = BL.SelectCustomerMaster(CmpCustomer.Text, "FillReportName", "", "","");
            int row1 = DtTestingnew.Rows.Count;
            FlxGrdCustItemMap.Rows.Count = 1;
            if (row1 > 0)
            {
                for (int i = 0; i < row1; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[FlxGrdCustItemMap.Rows.Count - 1, 1] = Convert.ToString(DtTestingnew.Rows[i]["ReportName"]);
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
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
        private void FlxGrdCustItemMap_Click(object sender, EventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 2)
            {
                int Currentrow = FlxGrdCustItemMap.Row;
                String ReportName = Convert.ToString(FlxGrdCustItemMap[Currentrow, 1]);
                if (CmpCustomer.Text == "SIEMENS" && ReportName == "Material Analysis Report")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//MB.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                   
                    String Invoice = TxtTermsType.Text;
                    string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", Invoice.ToString());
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
                    return;

                }
                else if (CmpCustomer.Text == "SIEMENS" && ReportName == "Weld Seam Ray Testing Report")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("WeldSeam", "Tbl_productionStatus", "Reports\\WeldSeam.rpt", "Workorderno", "Work Order No", "Reports\\WeldSeam.rpt", "", " ", 0, "", 0, 0, 0, "", "", "Itemcode", "Item Code", 0, "Wield Seam Ray Testing Report", 1);
                  //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//WeldSeam.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                    return;
                }
                else if (CmpCustomer.Text == "SIEMENS" && ReportName == "Dye Penetrant Detection Report")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("DyePenetrant", "Tbl_productionStatus", "Reports\\ASTM-SS321.rpt", "Workorderno", "Work Order No", "Reports\\ASTM-SS321.rpt", "", " ", 0, "", 0, 0, 0, "", "", "Itemcode", "Item Code", 0, "Dye Penetrant Detection Report", 1);
                    //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//ASTM-SS321.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                    return;
                }
                else if (CmpCustomer.Text == "SIEMENS" && ReportName == "Leakage Test Report")
                {
                    FrmLeakageReport RepNew = new FrmLeakageReport();
                    RepNew.ShowData(TxtTermsType.Text);
                    return;
                }
                else if (CmpCustomer.Text == "SIEMENS" && ReportName == "Pressure Test Report")
                {
                    FrmLeakageReport RepNew = new FrmLeakageReport();
                    RepNew.ShowData1(TxtTermsType.Text);
                    return;
                }
                else if (CmpCustomer.Text == "SIEMENS" && ReportName == "Dimension")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("MB FinalReport", "Tbl_FinalInspjob", "Reports\\MBFinalReport.rpt", "JobCardNo", "Work Order No", "Reports\\MBFinalReport.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Final Dimension", 1);       
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//MBFinalReport.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                  
                    String Invoice = TxtTermsType.Text;
                    string INSPNO = SW.SWGet_Name("InspNo", "Tbl_FinalInspjob", "JobCardNo", Invoice.ToString());
                    DataTable DtFill = new DataTable();
                    DtFill = BL.GETSUPPINSPDelete("SelectMgrnFinal", INSPNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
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
                    return;

                }
                else if (CmpCustomer.Text == "SIEMENS" && ReportName == "SC Dimension")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("MB SCReport", "viwbelscjob", "Reports\\MBFinalSCReport.rpt", "JobCardNo", "Work Order No", "Reports\\MBFinalSCReport.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "SC Dimension", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//MBFinalSCReport.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                   

                    String Invoice = TxtTermsType.Text;
                    string INSPNO = SW.SWGet_Name("InspNo", "viwbelscjob", "JobCardNo", Invoice.ToString());
                    DataTable DtFill = new DataTable();
                    DtFill = BL.GETSUPPINSPDelete("SelectMgrnSC", INSPNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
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
                    return;
                }
                if (CmpCustomer.Text == "VALVES" && ReportName == "Material Analysis Report")
                {


                    String Invoice = TxtTermsType.Text;
                    string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", Invoice.ToString());
                    DataTable Dtinsp = new DataTable();
                    Dtinsp = BL.GETSUPPINSPDelete("SelectINSpection", GRNNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
                    int row1 = Dtinsp.Rows.Count;
                    if (row1 > 0)
                     {
                         TxtTermsType.Text = Dtinsp.Rows[0]["InspNo"].ToString();
                     }

                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("RawMaterialInsp(TestReport)", "ViwBellowsGrn", "Reports\\TestReport(SuppInsp).rpt", "InspNo", "Work Order No", "Reports\\TestReport(SuppInsp).rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "RawMaterialInsp(TestReport)", 1);
                  //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//TestReport(SuppInsp).rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                   

                    //String Invoice = TxtTermsType.Text;
                    //string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", Invoice.ToString());
                    DataTable DtFill = new DataTable();
                    DtFill = BL.GETSUPPINSPDelete("SelectMgrnInvoice", TxtTermsType.Text, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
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
                    return;
                }
                else if (CmpCustomer.Text == "VALVES" && ReportName == "Dye Penetrant Detection Report")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("DyePenetrantExam", "ViwDyePenetrantRpt", "Reports\\DyePene.rpt", "JobCardNo", "Work Order No", "Reports\\DyePene.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//DyePene.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                    return;
                }
                else if (CmpCustomer.Text == "VALVES" && ReportName == "Helium Test Report")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("HeliumTestReport", "ViwHeliumRpt", "Reports\\LeakTest.rpt", "JobCardNo", "Work Order No", "Reports\\LeakTest.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//LeakTest.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                    return;
                }
                else if (CmpCustomer.Text == "VALVES" && ReportName == "Line Inspection")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("LineInspection", "ViwLINEINSPRateRpt", "Reports\\LineInspection.rpt", "JobCardNo", "Work Order No", "Reports\\StringRate.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Line Inspection", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//LineInspection.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                    return;
                }
                else if (CmpCustomer.Text == "VALVES" && ReportName == "Spring Rate")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("SpringRateReport", "ViwSpringRateRpt", "Reports\\StringRate.rpt", "JobCardNo", "Work Order No", "Reports\\StringRate.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Spring Rate", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//StringRate.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                    return;
                }
                else if (CmpCustomer.Text == "VALVES" && ReportName == "Dimension")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("Final Ins Report", "Tbl_FinalInspjob", "Reports\\FinalInspMB.rpt", "JobCardNo", "Work Order No", "Reports\\FinalInspMB.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Final Dimension", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//FinalInspMB.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();

                    String Invoice = TxtTermsType.Text;
                    string INSPNO = SW.SWGet_Name("InspNo", "Tbl_FinalInspjob", "JobCardNo", Invoice.ToString());
                    DataTable DtFill = new DataTable();
                    DtFill = BL.GETSUPPINSPDelete("SelectMgrnFinal", INSPNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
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
                    return;
                }
                if (CmpCustomer.Text == "INDUSTRIAL" && ReportName == "Material Analysis Report")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("RawMaterialInsp(TestReport)", "ViwBellowsGrn", "Reports\\TestReport(SuppInsp).rpt", "JobCardNo", "Work Order No", "Reports\\TestReport(SuppInsp).rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "RawMaterialInsp(TestReport)", 1);
                    //  ReportAssign("Bellows Material Analysis Report", "ViwBellowsGrn", "Reports\\MB.rpt", "JobCardNo", "Work Order No", "Reports\\MB.rpt", "MGrnno", "Grn no", 0, "MGrnno", 0, 1, 0, "SubItemCode", "Item Code", "", "", 0, "Material Analysis Report", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//TestReport(SuppInsp).rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                

                    String Invoice = TxtTermsType.Text;
                    string GRNNO = SW.SWGet_Name("MGrnno", "ViwBellowsGrn", "JobCardNo", Invoice.ToString());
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
                    return;
                }
                else if (CmpCustomer.Text == "INDUSTRIAL" && ReportName == "Dye Penetrant Detection Report")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("DyePenetrantExam", "ViwDyePenetrantRpt", "Reports\\DyePene.rpt", "JobCardNo", "Work Order No", "Reports\\DyePene.rpt", "", " ", 0, "", 0, 0, 0, "", " ", "", "", 0, "Dye Penetrant Exam", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//DyePene.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                    return;
                }
                else if (CmpCustomer.Text == "INDUSTRIAL" && ReportName == "Dimension")
                {
                    FrmRepNew RepNew = new FrmRepNew();
                    ReportAssign("Final Ins Report", "Tbl_FinalInspjob", "Reports\\FinalInspMB.rpt", "JobCardNo", "Work Order No", "Reports\\FinalInspMB.rpt", "", "", 0, "", 0, 0, 0, "", "", "", "", 0, "Final Dimension", 1);
                    RepNew.strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + TxtTermsType.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//FinalInspMB.rpt", RepNew.strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                   
                    String Invoice = TxtTermsType.Text;
                    string INSPNO = SW.SWGet_Name("InspNo", "Tbl_FinalInspjob", "JobCardNo", Invoice.ToString());
                    DataTable DtFill = new DataTable();
                    DtFill = BL.GETSUPPINSPDelete("SelectMgrnFinal", INSPNO, "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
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
                    return;

                }
            }
                        





        }

     
    }
}
