using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmScheduleSummaryReport: Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        String StrAction, ErrorResult, TmpInc;
        int IntIncNo;
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();


        public FrmScheduleSummaryReport()
        {
            InitializeComponent();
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
        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPurchaseSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmPurchaseSummaryReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {

                    Environment.Exit(0);
                }
                e.Cancel = true;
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            CmbPurchaseSummary.SelectedIndex = -1;
            CboMonth.SelectedIndex = -1;
            TxtLocationCode.Clear();
             TxtLocationName.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtScheduleNo.Clear();
                        TxtSchAmdNo.Clear();
                        TxtPartyCode.Clear();
                        TxtPartyName.Clear();
                        TxtOperationCode.Clear();
                        TxtOpName.Clear();
                        GrdPurchaseSummary.Rows.Count = 1;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbPurchaseSummary.Text != "")
            {
                LoadReport();
            }
            else
            {
                MessageBox.Show("Please Select Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            } 
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHLOCATION", "Location", MdlAuto.StrUserName, MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        break;

                    case "ScheduleNo":
                        if (CmbPurchaseSummary.Text == "Supplier Schedule")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHSCHEDULENO", "ScheduleNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, "", "");
                        }
                        else if (CmbPurchaseSummary.Text == "Supplier Schedule Amendment")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHSCHEDULENOAmd", "ScheduleNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtSchAmdNo.Text, "");
                        }
                        else if (CmbPurchaseSummary.Text == "Subcontractor Schedule")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTSCHEDULENO", "ScheduleNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtOperationCode.Text, "");
                        }
                        else
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTScheduleAmdNoNew", "ScheduleNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtPartyCode.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtOperationCode.Text, TxtSchAmdNo.Text);
                        }      
                        break;

                    case "VendorCode":

                       if (CmbPurchaseSummary.Text == "Supplier Schedule")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHVENDORCODE", "VendorCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, "", "");
                        }
                        else if (CmbPurchaseSummary.Text == "Supplier Schedule Amendment")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHVENDORCODEAMD", "VendorCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtSchAmdNo.Text, "");
                        }
                        else if (CmbPurchaseSummary.Text == "Subcontractor Schedule")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTVENDORCODE", "VendorCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtOperationCode.Text, "");
                        }
                        else
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTVENDORCODEAMD", "VendorCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtOperationCode.Text, TxtSchAmdNo.Text);
                        }      
                        break;
                        

                    case "PartCode":
                         if (CmbPurchaseSummary.Text == "Supplier Schedule")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHITEMCODE", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, "", "");
                        }
                        else if (CmbPurchaseSummary.Text == "Supplier Schedule Amendment")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHITEMCODEAMD", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtSchAmdNo.Text, "");
                        }
                        else if (CmbPurchaseSummary.Text == "Subcontractor Schedule")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTITEMCODE", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtOperationCode.Text, "");
                        }
                        else
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTITEMCODEAMD", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtOperationCode.Text, TxtSchAmdNo.Text);
                        }      
                        break;

                    case "Operation":

                      
                        if (CmbPurchaseSummary.Text == "Subcontractor Schedule")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTOPERATION", "Operation", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtPartyCode.Text, "");
                        }
                        else if (CmbPurchaseSummary.Text == "Subcontractor Schedule Amendment")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTOPERATIONAMD", "Operation", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtPartyCode.Text, TxtSchAmdNo.Text);
                        }      
                        break;
                    case "ScheduleAmdNo":


                        if (CmbPurchaseSummary.Text == "Supplier Schedule Amendment")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SCHScheduleAmdNo", "ScheduleAmdNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartyCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, "", "");
                        }
                        else if (CmbPurchaseSummary.Text == "Subcontractor Schedule Amendment")
                        {
                            SW.SWComSearch("ScheduleSummaryReportcallsearch", "SUBCONTScheduleAmdNo", "ScheduleAmdNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtScheduleNo.Text, TxtFrom.Text, TxtTo.Text, CboMonth.Text, TxtPartyCode.Text, TxtOperationCode.Text);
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
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "PartCode":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ScheduleNo":
                        TxtScheduleNo.Text = FrmViewNew.listvar;
                        break;
                    case "ScheduleAmdNo":
                        TxtSchAmdNo.Text = FrmViewNew.listvar;
                        break;
                    case "VendorCode":
                        TxtPartyCode.Text = FrmViewNew.listvar;
                        TxtPartyName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Operation":
                        TxtOperationCode.Text = FrmViewNew.listvar;
                        TxtOpName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadReport()
        {
            if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
            {

                if (CmbPurchaseSummary.Text == "Supplier Schedule")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 11;
                    GrdPurchaseSummary[0, 1] = "Schedule No";
                    GrdPurchaseSummary[0, 2] = "Schedule Date";
                    GrdPurchaseSummary[0, 3] = "Schedule Month";
                    GrdPurchaseSummary[0, 4] = "Supplier Code";
                    GrdPurchaseSummary[0, 5] = "Supplier Name";
                    GrdPurchaseSummary[0, 6] = "PONO";
                    GrdPurchaseSummary[0, 7] = "Item Code";
                    GrdPurchaseSummary[0, 8] = "Item Name";
                    GrdPurchaseSummary[0, 9] = "Customer PartNo";
                    GrdPurchaseSummary[0, 10] = "Schedule Qty";

                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseScheduleSummaryRpt(TxtLocationCode.Text, TxtScheduleNo.Text, TxtItemCode.Text, TxtOperationCode.Text, TxtPartyCode.Text, CboMonth.Text, TxtSchAmdNo.Text, CmbPurchaseSummary.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "btnProcess");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["ScheduleNo"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["ScheduleDate"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["ScheduleMonth"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["SupplierCode"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["SupplierName"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["PONO"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["ScheduleQty"].ToString();

                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Supplier Schedule Amendment")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 14;
                    GrdPurchaseSummary[0, 1] = "Schedule Amd No";
                    GrdPurchaseSummary[0, 2] = "Schedule Amd Date";
                    GrdPurchaseSummary[0, 3] = "Schedule No";
                    GrdPurchaseSummary[0, 4] = "Schedule Date";
                    GrdPurchaseSummary[0, 5] = "Schedule Month";
                    GrdPurchaseSummary[0, 6] = "Supplier Code";
                    GrdPurchaseSummary[0, 7] = "Supplier Name";
                    GrdPurchaseSummary[0, 8] = "PONO";
                    GrdPurchaseSummary[0, 9] = "Item Code";
                    GrdPurchaseSummary[0, 10] = "Item Name";
                    GrdPurchaseSummary[0, 11] = "Customer PartNo";
                    GrdPurchaseSummary[0, 12] = "Schedule Qty";
                    GrdPurchaseSummary[0, 13] = "Amendment Qty";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseScheduleSummaryRpt(TxtLocationCode.Text, TxtScheduleNo.Text, TxtItemCode.Text, TxtOperationCode.Text, TxtPartyCode.Text, CboMonth.Text, TxtSchAmdNo.Text, CmbPurchaseSummary.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "btnProcess");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["SchAmdNo"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["SchAmdDt"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["SchNo"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["SchDt"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["SuppCode"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["SupplierName"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["PONO"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdPurchaseSummary[i + 1, 11] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 12] = DtDatas.Rows[i]["ScheduleQty"].ToString();
                            GrdPurchaseSummary[i + 1, 13] = DtDatas.Rows[i]["AmendmentQty"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Subcontractor Schedule")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 13;

                    GrdPurchaseSummary[0, 1] = "Schedule No";
                    GrdPurchaseSummary[0, 2] = "Schedule Date";
                    GrdPurchaseSummary[0, 3] = "Schedule Month";
                    GrdPurchaseSummary[0, 4] = "SubContract Code";
                    GrdPurchaseSummary[0, 5] = "SubContract Name";
                    GrdPurchaseSummary[0, 6] = "Item Code";
                    GrdPurchaseSummary[0, 7] = "Item Name";
                    GrdPurchaseSummary[0, 8] = "Customer PartNo";
                    GrdPurchaseSummary[0, 9] = "PONO";
                    GrdPurchaseSummary[0, 10] = "Operation Code";
                    GrdPurchaseSummary[0, 11] = "Operation Name";
                    GrdPurchaseSummary[0, 12] = "Schedule Qty";

                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseScheduleSummaryRpt(TxtLocationCode.Text, TxtScheduleNo.Text, TxtItemCode.Text, TxtOperationCode.Text, TxtPartyCode.Text, CboMonth.Text, TxtSchAmdNo.Text, CmbPurchaseSummary.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "btnProcess");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["ScheduleNo"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["ScheduleDate"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["SchMonth"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["SubContractCode"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["SubContractName"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["PartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["PONO"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["OpCode"].ToString();
                            GrdPurchaseSummary[i + 1, 11] = DtDatas.Rows[i]["OperationName"].ToString();
                            GrdPurchaseSummary[i + 1, 12] = DtDatas.Rows[i]["SchQty"].ToString();
                            //  GrdPurchaseSummary[i + 1, 13] = DtDatas.Rows[i]["AmendmentQty"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else
                {

                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 16;

                    GrdPurchaseSummary[0, 1] = "SubConPo Sch AmdNo";
                    GrdPurchaseSummary[0, 2] = "SubConPo SchAmd Date";
                    GrdPurchaseSummary[0, 3] = "Schedule No";
                    GrdPurchaseSummary[0, 4] = "Schedule Date";
                    GrdPurchaseSummary[0, 5] = "Schedule Month";
                    GrdPurchaseSummary[0, 6] = "SubContract Code";
                    GrdPurchaseSummary[0, 7] = "SubContract Name";
                    GrdPurchaseSummary[0, 8] = "Item Code";
                    GrdPurchaseSummary[0, 9] = "Item Name";
                    GrdPurchaseSummary[0, 10] = "Customer PartNo";
                    GrdPurchaseSummary[0, 11] = "PONO";
                    GrdPurchaseSummary[0, 12] = "Operation Code";
                    GrdPurchaseSummary[0, 13] = "Operation Name";
                    GrdPurchaseSummary[0, 14] = "Schedule Qty";
                    GrdPurchaseSummary[0, 15] = "Amendment Qty";

                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseScheduleSummaryRpt(TxtLocationCode.Text, TxtScheduleNo.Text, TxtItemCode.Text, TxtOperationCode.Text, TxtPartyCode.Text, CboMonth.Text, TxtSchAmdNo.Text, CmbPurchaseSummary.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "btnProcess");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["SubConPoSchAmdNo"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["SubConPoSchAmdDate"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["ScheduleNo"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["ScheduleDate"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["ScheduleMonth"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["SubContractCode"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["SubContractName"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 11] = DtDatas.Rows[i]["PONO"].ToString();
                            GrdPurchaseSummary[i + 1, 12] = DtDatas.Rows[i]["OperationCode"].ToString();
                            GrdPurchaseSummary[i + 1, 13] = DtDatas.Rows[i]["OperationName"].ToString();
                            GrdPurchaseSummary[i + 1, 14] = DtDatas.Rows[i]["ScheduleQty"].ToString();
                            GrdPurchaseSummary[i + 1, 15] = DtDatas.Rows[i]["AmendmentQty"].ToString();
                            //  GrdPurchaseSummary[i + 1, 13] = DtDatas.Rows[i]["AmendmentQty"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
            }
         
        }

      
        private void CmbPurchaseSummary_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbPurchaseSummary.Text == "Supplier Schedule")
            {
                label25.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label22.Visible = false;
                LblSchNo.Visible = false;
                TxtSchAmdNo.Visible = false;
                label8.Visible = false;
       
                    
            }
            else if (CmbPurchaseSummary.Text == "Supplier Schedule Amendment")
            {
                label25.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label22.Visible = false;
                LblSchNo.Visible = true;
                TxtSchAmdNo.Visible = true;
                label8.Visible = true;
            }
            else if (CmbPurchaseSummary.Text == "Subcontractor Schedule")
            {
                LblSchNo.Visible = false;
                TxtSchAmdNo.Visible = false;
                label8.Visible = false;
                label25.Visible = true;
                TxtOperationCode.Visible = true;
                TxtOpName.Visible = true;
            }
            else
            {
                label25.Visible = true;
                TxtOperationCode.Visible = true;
                TxtOpName.Visible = true;
                LblSchNo.Visible = true;
                TxtSchAmdNo.Visible = true;
                label8.Visible = true;
            }
        }


        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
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
                if (CmbPurchaseSummary.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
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
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtScheduleNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("ScheduleNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ScheduleNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ScheduleNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheduleNo_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtScheduleNo_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("VendorCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("VendorCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("VendorCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyCode_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void TxtPartyCode_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;
        }

        private void TxtItemCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter_1(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtItemCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave_1(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtOperationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperationCode_Enter_1(object sender, EventArgs e)
        {
            label22.Visible = true;
        }

        private void TxtOperationCode_Leave_1(object sender, EventArgs e)
        {
            label22.Visible = false;
        }

        private void TxtSchAmdNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("ScheduleAmdNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchAmdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ScheduleAmdNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchAmdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ScheduleAmdNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseScheduleSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchAmdNo_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSchAmdNo_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void FrmScheduleSummaryReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdPurchaseSummary);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbPurchaseSummary.Text = "Supplier Schedule";
        }

        private void BtunPrnt_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdPurchaseSummary.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdPurchaseSummary.PrintGrid("ScheduleSummary",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

      
    }
}
