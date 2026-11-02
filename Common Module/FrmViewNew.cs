using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Runtime.InteropServices;

namespace SWOT_MFG
{
    public partial class FrmViewNew : Form
    {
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

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DbLayer dblay = new DbLayer();

        public static string listvar;
        public static string ListSubVar;
        public static string ListSubVar1;
        public static string ListSubVar2;
        public static string ListSubVar3;
        public static string ListSubVar4;
        public static string ListSubVar5;
        public static string ListSubVar6;
        public static string ListSubVar7;

        public static bool AscFlag;
        public static string strField1;
        public static string strField2;
        public static string strHeaderName;
        public static string strHeaderCode;
        public static string strOrdSQL;
        public static bool selFlag;
        public static string FlagName;
        public static string DtList;
        public static string Rows;

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        DataSet ds = new DataSet();

        SWOT_MFG.CLSFrm FrmCLS = new SWOT_MFG.CLSFrm();

        #region Form View
        public FrmViewNew(Form Frm, string ScName)
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);

            FlagName = ScName;

            if (ScName == "UserRights")
            {
                FrmCLS.UserRightsSp = (SWOT_MFG.UserRights)Frm;
            }
            else if (ScName == "PendingProductionEntry")
            {
                FrmCLS.PendingProductionEntrySp = (SWOT_MFG.PendingProductionEntry)Frm;
            }
            else if (ScName == "DeliveryChallenRpt")
            {
                FrmCLS.DeliveryChallenSummaryReportSP = (SWOT_MFG.DeliveryChallenSummaryReport)Frm;
            }
            else if (ScName == "ScDcApproval")
            {
                FrmCLS.FrmScDcReturnableCopySP = (SWOT_MFG.FrmScDcReturnableCopy)Frm;
            }
            else if (ScName == "MainMaterialCategoryMaster")
            {
                FrmCLS.MaterialCategoryMasterSP = (SWOT_MFG.MaterialCategoryMaster)Frm;
            }

            else if (ScName == "PTRRpt")
            {
                FrmCLS.FrmPTRReportSP = (SWOT_MFG.FrmPTRReport)Frm;
            }
            else if (ScName == "ShearingLayoutApproval")
            {
                FrmCLS.ShearingLayoutApprovalSp = (SWOT_MFG.ShearingLayoutApproval)Frm;
            }

            else if (ScName == "FrmPlanVsActual")
            {
                FrmCLS.FrmPlanVsActualSP = (SWOT_MFG.FrmPlanVsActual)Frm;
            }
            else if (ScName == "ITCREPORT")
            {
                FrmCLS.ITCREPORTSP = (SWOT_MFG.ITCREPORT)Frm;
            }
            else if (ScName == "ItemDrawingReport")
            {
                FrmCLS.FrmItemDrawingReportsp = (SWOT_MFG.FrmItemDrawingReport)Frm;
            }
            else if (ScName == "FrmProductionProcessCostReport")
            {
                FrmCLS.FrmProductionProcessCostReportsp = (SWOT_MFG.FrmProductionProcessCostReport)Frm;
            }
            else if (ScName == "ReworkItemMap")
            {
                FrmCLS.FrmReworkItemMapsp = (SWOT_MFG.FrmReworkItemMap)Frm;
            }


            else if (ScName == "DeliveryChallenRpt")
            {
                FrmCLS.DeliveryChallenSummaryReportSP = (SWOT_MFG.DeliveryChallenSummaryReport)Frm;
            }



            else if (ScName == "ProdRequest")
            {
                FrmCLS.FrmProductionRequestSp = (SWOT_MFG.FrmProductionRequest)Frm;
            }

            else if (ScName == "FrmFinalProductIssue")
            {
                FrmCLS.FrmFinalProductIssuesp = (SWOT_MFG.FrmFinalProductIssue)Frm;
            }
            else if (ScName == "DespatchPlanUpload")
            {
                FrmCLS.FrmDespatchPlanUploadSp = (SWOT_MFG.FrmDespatchPlanUpload)Frm;
            }
            else if (ScName == "PrdEntryIdealReport")
            {
                FrmCLS.FrmProductionEntryidealHouresReportSp = (SWOT_MFG.FrmProductionEntryidealHouresReport)Frm;
            }
            else if (ScName == "RejetionNewAnalysis")
            {
                FrmCLS.FrmRejectionNewAnalysisSp = (SWOT_MFG.FrmRejectionNewAnalysis)Frm;
            }
            else if (ScName == "CustomerDocumentMap")
            {
                FrmCLS.FrmCustomerVsDocumentSp = (SWOT_MFG.FrmCustomerVsDocument)Frm;
            }
            else if (ScName == "TaskEntry")
            {
                FrmCLS.TaskEntrySp = (SWOT_MFG.TaskEntry)Frm;
            }
            else if (ScName == "PlanRpt")
            {
                FrmCLS.FrmPlanSummaryReportSp = (SWOT_MFG.FrmPlanSummaryReport)Frm;
            }
            else if (ScName == "PurchaseScheduleSummaryRpt")
            {
                FrmCLS.FrmScheduleSummaryReportSp = (SWOT_MFG.FrmScheduleSummaryReport)Frm;
            }
            else if (ScName == "PlanFailureRpt")
            {
                FrmCLS.FrmDespatchFailureReportSp = (SWOT_MFG.FrmDespatchFailureReport)Frm;
            }
            else if (ScName == "FrmRFQReport")
            {
                FrmCLS.FrmRFQReportSp = (SWOT_MFG.FrmRFQReport)Frm;
            }
            else if (ScName == "FrmFianlProductRequstion")
            {
                FrmCLS.FrmFianlProductRequstionsp = (SWOT_MFG.FrmFianlProductRequstion)Frm;
            }
            else if (ScName == "FrmOrderAcceptance")
            {
                FrmCLS.FrmOrderAcceptancesp = (SWOT_MFG.FrmOrderAcceptance)Frm;
            }
            else if (ScName == "CustComplaintApproval")
            {
                FrmCLS.FrmCustomerComplaintApprovalSp = (SWOT_MFG.FrmCustomerComplaintApproval)Frm;
            }
            else if (ScName == "CustomerCompliantReport")
            {
                FrmCLS.CustCompRepSP = (SWOT_MFG.CustCompRep)Frm;
            }
            else if (ScName == "ToolBomReport")
            {
                FrmCLS.FrmToolBomReportsp = (SWOT_MFG.FrmToolBomReport)Frm;
            }
            else if (ScName == "PDIRpt")
            {
                FrmCLS.FrmPDISummaryReportSp = (SWOT_MFG.FrmPDISummaryReport)Frm;
            }
            else if (ScName == "CustomerCompliant")
            {
                FrmCLS.FrmCustomerComplaintSp = (SWOT_MFG.FrmCustomerComplaint)Frm;
            }
            else if (ScName == "StatusApproval")
            {
                FrmCLS.FrmApprovalStatusSP = (SWOT_MFG.FrmApprovalStatus)Frm;
            }

            else if (ScName == "InhousePpmRpt")
            {
                FrmCLS.FrmInhousePpmRptSp = (SWOT_MFG.FrmInhousePpmRpt)Frm;
            }

            else if (ScName == "TentativeSchRpt")
            {
                FrmCLS.FrmTentativeSchRptSp = (SWOT_MFG.FrmTentativeSchRpt)Frm;
            }

            else if (ScName == "OperationStage")
            {
                FrmCLS.FrmOperationStageWiseReportsp = (SWOT_MFG.FrmOperationStageWiseReport)Frm;
            }
            else if (ScName == "CashExpenses")
            {
                FrmCLS.FrmCashExpensesSp = (SWOT_MFG.FrmCashExpenses)Frm;
            }
            else if (ScName == "ScheduleApproval")
            {
                FrmCLS.FrmScheduleApprovalSp = (SWOT_MFG.FrmScheduleApproval)Frm;
            }
            else if (ScName == "ToolFpDash")
            {
                FrmCLS.FrmToolFlowProcessDashSP = (SWOT_MFG.FrmToolFlowProcessDash)Frm;
            }
            else if (ScName == "Summaryrpt")
            {
                FrmCLS.SummarySp = (SWOT_MFG.Summary)Frm;
            }
            else if (ScName == "SCGrn")
            {
                FrmCLS.FrmSCGrnSp = (SWOT_MFG.FrmSCGrn)Frm;
            }
            else if (ScName == "FrmBatchNo")
            {
                FrmCLS.FrmBatchNosp = (SWOT_MFG.FrmBatchNo)Frm;
            }

            else if (ScName == "JsonInvoice")
            {
                FrmCLS.FrmJsonInvoiceSp = (SWOT_MFG.FrmJsonInvoice)Frm;
            }
            else if (ScName == "InvoiceRptBellows")
            {
                FrmCLS.InvoiceReportBellowssp = (SWOT_MFG.InvoiceReportBellows)Frm;
            }
            else if (ScName == "ShearingReqDB")
            {
                FrmCLS.FrmShearingRequestDBsp = (SWOT_MFG.FrmShearingRequestDB)Frm;
            }
            else if (ScName == "ODRequestEmp")
            {
                FrmCLS.FrmODRequestEmpSp = (SWOT_MFG.FrmODRequestEmp)Frm;
            }
            else if (ScName == "MAtCutList")
            {
                FrmCLS.FrmMaterialCutListsp = (SWOT_MFG.FrmMaterialCutList)Frm;
            }
            else if (ScName == "FrmMachineHours")
            {
                FrmCLS.FrmMachineIdealHoursSP = (SWOT_MFG.FrmMachineIdealHours)Frm;
            }
            else if (ScName == "ManuprocessRpt")
            {
                FrmCLS.FrmMaterialStatusReportSp = (SWOT_MFG.FrmMaterialStatusReport)Frm;
            }
            else if (ScName == "FrmSupplierGrnSummary")
            {
                FrmCLS.FrmSupplierGrnSummarysp = (SWOT_MFG.FrmSupplierGrnSummary)Frm;
            }
            else if (ScName == "MaterialIssue")
            {
                FrmCLS.FrmMatIssueSp = (SWOT_MFG.FrmMatIssue)Frm;
            }
            else if (ScName == "ScDcVsGrnRptNew")
            {
                FrmCLS.FrmScDcVsGrnRptNewSp = (SWOT_MFG.FrmScDcVsGrnRptNew)Frm;
            }
            else if (ScName == "QuantityMIS")
            {
                FrmCLS.QuantityMISSp = (SWOT_MFG.QuantityMIS)Frm;
            }
       
            else if (ScName == "FrmProductionEntryReports")
            {
                FrmCLS.FrmProductionEntryReportssp = (SWOT_MFG.FrmProductionEntryReports)Frm;
            }
            else if (ScName == "OpeartionWiseOpeartor")
            {
                FrmCLS.OperatorwiseOperationSp = (SWOT_MFG.OperatorwiseOperation)Frm;
            }
            else if (ScName == "ItemDrawingApproval")
            {
                FrmCLS.FrmItemDrawingAppSp = (SWOT_MFG.FrmItemDrawingApp)Frm;
            }
            else if (ScName == "CNCProdEntryNew")
            {
                FrmCLS.FrmCNCProductionEntryNewSp = (SWOT_MFG.FrmCNCProductionEntryNew)Frm;
            }
            else if (ScName == "PLCP")
            {
                FrmCLS.FrmPLCPSp = (SWOT_MFG.FrmPLCP)Frm;
            }

            else if (ScName == "PV")
            {
                FrmCLS.FrmPVSp = (SWOT_MFG.FrmPV)Frm;
            }
            else if (ScName == "PLCP")
            {
                FrmCLS.FrmPLCPSp = (SWOT_MFG.FrmPLCP)Frm;
            }

            else if (ScName == "Employeeoperation")
            {
                FrmCLS.FrmEmployeeOperationMappingsp = (SWOT_MFG.FrmEmployeeOperationMapping)Frm;
            }
            else if (ScName == "CostCenter")
            {
                FrmCLS.FrmCostCenterSp = (SWOT_MFG.FrmCostCenter)Frm;
            }
            else if (ScName == "ToolFlowReport")
            {
                FrmCLS.FrmToolFlowprocessReportSp = (SWOT_MFG.FrmToolFlowprocessReport)Frm;
            }
            else if (ScName == "PoAlternateMapping")
            {
                FrmCLS.FrmPOAlternatemappingsp = (SWOT_MFG.FrmPOAlternatemapping)Frm;
            }
            else if (ScName == "ToolPrdSummReport")
            {
                FrmCLS.FrmToolProductionSummarySp = (SWOT_MFG.FrmToolProductionSummary)Frm;
            }
            else if (ScName == "SkillUpdate")
            {
                FrmCLS.FrmSkillUpdateSp = (SWOT_MFG.FrmSkillUpdate)Frm;
            }
            else if (ScName == "SkillMatrixRpt")
            {
                FrmCLS.FrmSkillMatrixReportSp = (SWOT_MFG.FrmSkillMatrixReport)Frm;
            }

            else if (ScName == "PoAmendServiceGST")
            {
                FrmCLS.FrmServicePoAmendmentGSTSp = (SWOT_MFG.FrmServicePoAmendmentGST)Frm;
            }

            else if (ScName == "SkillMaster")
            {
                FrmCLS.FrmSkillMasterSp = (SWOT_MFG.FrmSkillMaster)Frm;
            }

            else if (ScName == "ContactReview")
            {
                FrmCLS.FrmContactReviewSp = (SWOT_MFG.FrmContactReview)Frm;
            }
            else if (ScName == "RECEIPTSUMMARY")
            {
                FrmCLS.ReceiptSummarySp = (SWOT_MFG.ReceiptSummary)Frm;
            }
            else if (ScName == "PartContReport")
            {
                FrmCLS.FrmPartConvertionSummaryRptSp = (SWOT_MFG.FrmPartConvertionSummaryRpt)Frm;
            }
            else if (ScName == "ProductCost")
            {
                FrmCLS.FrmProductCostRptSp = (SWOT_MFG.FrmProductCostRpt)Frm;
            }
            else if (ScName == "EnqFlowprocess")
            {
                FrmCLS.FrmFlowProcessEnquirySP = (SWOT_MFG.FrmFlowProcessEnquiry)Frm;
            }


            else if (ScName == "MaintainSchNew")
            {
                FrmCLS.FrmMaintenanceSchNewSp = (SWOT_MFG.FrmMaintenanceSchNew)Frm;
            }
            else if (ScName == "MaintainAcknowl")
            {
                FrmCLS.FrmMacBrkDownMainAcknowledgeSp = (SWOT_MFG.FrmMacBrkDownMainAcknowledge)Frm;
            }


            else if (ScName == "MeterReadingDetails")
            {
                FrmCLS.FrmMeterReadingdetailsSp = (SWOT_MFG.FrmMeterReadingdetails)Frm;
            }
            else if (ScName == "MTBFReport")
            {
                FrmCLS.FrmMTBFReportSp = (SWOT_MFG.FrmMTBFReport)Frm;
            }
            else if (ScName == "UpTime")
            {
                FrmCLS.FrmUpTimeReportSp = (SWOT_MFG.FrmUpTimeReport)Frm;
            }
            else if (ScName == "PoRateAverage")
            {
                FrmCLS.PoRateAveragesp = (SWOT_MFG.PoRateAverage)Frm;
            }
            else if (ScName == "PlanConfirm")
            {
                FrmCLS.FrmMaintenancePlanConfirmationSp = (SWOT_MFG.FrmMaintenancePlanConfirmation)Frm;
            }
            else if (ScName == "PartviceSalesAuditRpt")
            {
                FrmCLS.PartviceSalesAuditRptsp = (SWOT_MFG.PartviceSalesAuditRpt)Frm;
            }

            else if (ScName == "ItemProductionSummary")
            {
                FrmCLS.FrmProductionItemSummaryReportSp = (SWOT_MFG.FrmProductionItemSummaryReport)Frm;
            }
            else if (ScName == "Receipt")
            {
                FrmCLS.FrmReceiptssp = (SWOT_MFG.FrmReceipts)Frm;
            }
            else if (ScName == "SCInGST")
            {
                FrmCLS.SC_IncomingGSTSp = (SWOT_MFG.SC_IncomingGST)Frm;
            }
            else if (ScName == "IndentVsPORpt")
            {
                FrmCLS.IndentVsPORptsp = (SWOT_MFG.IndentVsPORpt)Frm;
            }
            else if (ScName == "InventoryRpt")
            {
                FrmCLS.FrmInventoryRptSP = (SWOT_MFG.FrmInventoryRpt)Frm;
            }
            else if (ScName == "OperationGroup")
            {
                FrmCLS.FrmOperationGroupSp = (SWOT_MFG.FrmOperationGroup)Frm;
            }
            else if (ScName == "FamilyMapping")
            {
                FrmCLS.FrmFamilyMappingSp = (SWOT_MFG.FrmFamilyMapping)Frm;
            }

            else if (ScName == "SCDc")
            {
                FrmCLS.FrmSubDcSp = (SWOT_MFG.FrmSubDc)Frm;
            }
            else if (ScName == "ProcessDayWise")
            {
                FrmCLS.FrmProcessDayWiseMISSp = (SWOT_MFG.FrmProcessDayWiseMIS)Frm;
            }
            else if (ScName == "PrdEntry")
            {
                FrmCLS.FrmPrdEntsp = (SWOT_MFG.FrmPrdEnt)Frm;
            }
            else if (ScName == "ReceiptReport")
            {
                FrmCLS.FrmRegisterReportSp = (SWOT_MFG.FrmRegisterReport)Frm;
            }
            else if (ScName == "RejetionAnalysis")
            {
                FrmCLS.FrmRejectionAnalysisSp = (SWOT_MFG.FrmRejectionAnalysis)Frm;
            }
            else if (ScName == "POApproval")
            {
                FrmCLS.PurchaseOrderApprovalsp = (SWOT_MFG.FrmPurchaseOrderApproval)Frm;
            }
            else if (ScName == "PlanVsInvoice")
            {
                FrmCLS.FrmPlanVsInvoiceSp = (SWOT_MFG.FrmPlanVsInvoice)Frm;
            }
            else if (ScName == "JobcardVSGRNStatus")
            {
                FrmCLS.FrmJobcardVSGRNStatusSp = (SWOT_MFG.FrmJobcardVSGRNStatusNEW)Frm;
            }
            else if (ScName == "ItemStockRpt")
            {
                FrmCLS.FrmItemVsStageWiseReportSp = (SWOT_MFG.FrmItemVsStageWiseReport)Frm;
            }
            else if (ScName == "InstrumentGaugerpt")
            {
                FrmCLS.InstrumentGaugerptSp = (SWOT_MFG.FrmInstrumentGaugeRpt)Frm;
            }
            else if (ScName == "InOutStockMovement")
            {
                FrmCLS.InOutStockMovementSp = (SWOT_MFG.FrmInOutStockMovement)Frm;
            }
            else if (ScName == "FlashSupplier")
            {
                FrmCLS.FrmFlashReportsp = (SWOT_MFG.FrmFlashReport)Frm;
            }
            else if (ScName == "UnApproval")
            {
                FrmCLS.FrmUnApprovedVendorMappingsp = (SWOT_MFG.FrmUnApprovedVendorMapping)Frm;
            }
            else if (ScName == "InOutMoveRpt")
            {
                FrmCLS.InOutMoveRptSp = (SWOT_MFG.InOutStockMovementRpt)Frm;
            }
            else if (ScName == "SalesSummary")
            {
                FrmCLS.FrmSalesSummarySp = (SWOT_MFG.FrmSalesSummary)Frm;
            }
            else if (ScName == "PrintBar")
            {
                FrmCLS.PrintBarCodeSp = (SWOT_MFG.PrintBarCode)Frm;
            }
            else if (ScName == "ProdEntryNew")
            {
                FrmCLS.FrmProductionEntryNewSp = (SWOT_MFG.FrmProductionEntryNew)Frm;
            }

            else if (ScName == "WOGST")
            {
                FrmCLS.WorkOrderGSTSp = (SWOT_MFG.WorkOrderGST)Frm;
            }
            else if (ScName == "WOAMNDGST")
            {
                FrmCLS.WorkOrderAmendMentGSTSp = (SWOT_MFG.WorkOrderAmendMentGST)Frm;
            }
            else if (ScName == "ToolMatReq")
            {
                FrmCLS.FrmToolMaterialReqSp = (SWOT_MFG.FrmToolMaterialReq)Frm;
            }
            else if (ScName == "ToolProduction")
            {
                FrmCLS.FrmToolPrdEntrySp = (SWOT_MFG.FrmToolPrdEntry)Frm;
            }
            else if (ScName == "ProductionZigSummary")
            {
                FrmCLS.FrmProductionZigSummarysp = (SWOT_MFG.FrmProductionZigSummary)Frm;
            }
            else if (ScName == "MacBrkReqTool")
            {
                FrmCLS.FrmMacBrkReqToolsp = (SWOT_MFG.FrmMacBrkReqTool)Frm;
            }
            else if (ScName == "ProductSubOper")
            {
                FrmCLS.FrmProdTypeVsSubconOprMapsp = (SWOT_MFG.FrmProdTypeVsSubconOprMap)Frm;
            }
            else if (ScName == "ToolFlowProcess")
            {
                FrmCLS.FrmToolFlowProcessDashSP = (SWOT_MFG.FrmToolFlowProcessDash)Frm;

                //FrmCLS.FrmToolFlowProcesssp = (SWOT_MFG.FrmToolFlowProcessDash)Frm;
            }
            else if (ScName == "BOMTemplate")
            {
                FrmCLS.FrmBOMTemplateSp = (SWOT_MFG.FrmBOMTemplate)Frm;
            }
            else if (ScName == "MacBrkMainTool")
            {
                FrmCLS.FrmMacBrkDownMainToolsp = (SWOT_MFG.FrmMacBrkDownMainTool)Frm;
            }
            else if (ScName == "MaintainenceHistoryItem")
            {
                FrmCLS.MaintainenceHistoryItemSp = (SWOT_MFG.FrmMaintainenceHistory)Frm;
            }
            else if (ScName == "Maintainbrkdown")
            {
                FrmCLS.Maintainbrkdownsp = (SWOT_MFG.FrmMaintanenceBreakdown)Frm;
            }
            else if (ScName == "EmpAssign")
            {
                FrmCLS.FrmEmployeeAssigningSp = (SWOT_MFG.FrmEmployeeAssigning)Frm;
            }
            else if (ScName == "ServicePoGST")
            {
                FrmCLS.FrmServicePoGSTsp = (SWOT_MFG.FrmServicePoGST)Frm;
            }
            else if (ScName == "MaintainSch")
            {
                FrmCLS.FrmMaintenanceSchSp = (SWOT_MFG.FrmMaintenanceSch)Frm;
            }
            else if (ScName == "MaintainenceListItem")
            {
                FrmCLS.MaintainenceListItemSp = (SWOT_MFG.FrmMaintanenceItemList)Frm;
            }
            else if (ScName == "AssigningmentConfirmation")
            {
                FrmCLS.FrmAssigningmentConfirmationSp = (SWOT_MFG.FrmAssignmentConfirmation)Frm;
            }

            else if (ScName == "SCPOApproval")
            {
                FrmCLS.SubContractorApprovalSp = (SWOT_MFG.FrmSubContractorApproval)Frm;
            }
            else if (ScName == "VendorApprove")
            {
                FrmCLS.VendorApprovalSp = (SWOT_MFG.FrmVendorApproval)Frm;
            }
            else if (ScName == "ProductFlow")
            {
                FrmCLS.FrmProdTypeVsFlowProcesssp = (SWOT_MFG.FrmProdTypeVsFlowProcess)Frm;
            }
            else if (ScName == "PricePanelApproval")
            {
                FrmCLS.PricepanelApprovalSp = (SWOT_MFG.PricepanelApproval)Frm;
            }
            else if (ScName == "MaintanenceItem")
            {
                FrmCLS.FrmMaintainsp = (SWOT_MFG.FrmMaintanenceItem)Frm;
            }
            else if (ScName == "WOInternal")
            {
                FrmCLS.FrmInternalWoSp = (SWOT_MFG.FrmInternalWo)Frm;
            }
            else if (ScName == "SCPoGST")
            {
                FrmCLS.FrmSCPOGSTSp = (SWOT_MFG.FrmSCPOGST)Frm;
            }
            else if (ScName == "SCPoAmdGST")
            {
                FrmCLS.FrmSCPOAmdGSTSp = (SWOT_MFG.FrmSCPOAmdGST)Frm;
            }
            else if (ScName == "ShearingReq")
            {
                FrmCLS.FrmShearingRequestsp = (SWOT_MFG.FrmShearingRequest)Frm;
            }
            else if (ScName == "IndentApproval")
            {
                FrmCLS.FrmindentAppSp = (SWOT_MFG.FrmPurIndApp)Frm;
            }
                
           else if (ScName == "CaseExpApproval")
            {
                FrmCLS.FrmCashExpenseApprovalSP = (SWOT_MFG.FrmCashExpenseApproval)Frm;
            }
            else if (ScName == "InvoiceGST")
            {
                FrmCLS.frmInvoiceGSTsp = (SWOT_MFG.frmInvoiceGST)Frm;
            }
            else if (ScName == "MODULEMASTER")
            {
                FrmCLS.FrmMayaModulessp = (SWOT_MFG.FrmMayaModules)Frm;
            }

            else if (ScName == "Marketing Purchase Return")
            {
                FrmCLS.frmPurchasereturnSp = (SWOT_MFG.frmPurchasereturn)Frm;
            }
            else if (ScName == "OverAllInvoiceSummaryReport")
            {
                FrmCLS.FrmSalesMRPSp = (SWOT_MFG.FrmSalesMRP)Frm;
            }

            else if (ScName == "ToolMatIssue")
            {
                FrmCLS.FrmToolMaterialIssueSp = (SWOT_MFG.FrmToolMaterialIssue)Frm;
            }
            else if (ScName == "ToolBom")
            {
                FrmCLS.FrmToolBOMsp = (SWOT_MFG.FrmToolBOM)Frm;
            }
            else if (ScName == "EnquiryBOM")
            {
                FrmCLS.FrmBomEnquirySp = (SWOT_MFG.FrmBomEnquiry)Frm;
            }
            else if (ScName == "ScheduleSummaryReport")
            {
                FrmCLS.FrmScheduleSummarySp = (SWOT_MFG.FrmScheduleSummary)Frm;
            }
            else if (ScName == "Release")
            {
                FrmCLS.FrmReleasesp = (SWOT_MFG.ReleaseScreen)Frm;
            }

            else if (ScName == "ServicePayableReport")
            {
                FrmCLS.ServicePayableReportsp = (SWOT_MFG.ServicePayableReport)Frm;
            }

            else if (ScName == "ServiceInput")
            {
                FrmCLS.ServiceRegistersp = (SWOT_MFG.ServiceRegister)Frm;
            }

            else if (ScName == "HUndiGrn")
            {
                FrmCLS.FrmHundiGrnEntrysp = (SWOT_MFG.FrmHundiGrnEntry)Frm;
            }
            else if (ScName == "ItemMasterTemp")
            {
                FrmCLS.FrmItemMasterTempSP = (SWOT_MFG.FrmItemMasterTemp)Frm;
            }
            else if (ScName == "ItemMasterTemplate")
            {
                FrmCLS.ItemMasterTemplateSp = (SWOT_MFG.ItemMasterTemplate)Frm;
            }
            else if (ScName == "GenerateBOM")
            {
                FrmCLS.FrmGenerateBomSP = (SWOT_MFG.FrmGenerateBom)Frm;
            }
            else if (ScName == "ChequeUsage")
            {
                FrmCLS.FrmChequeUsageReportSp = (SWOT_MFG.FrmChequeUsageReport)Frm;
            }

            else if (ScName == "Scrap")
            {
                FrmCLS.ScrapReportSp = (SWOT_MFG.ScrapReport)Frm;
            }


            else if (ScName == "SerialNoAllocation")
            {
                FrmCLS.SerialNoAllocationRptSp = (SWOT_MFG.SerialNoAllocationRpt)Frm;
            }

            else if (ScName == "PurchaseBudget")
            {
                FrmCLS.FrmPurIndentBudgetSp = (SWOT_MFG.FrmPurIndentBudget)Frm;
            }

            #region Marketing

            if (ScName == "UserRoleMaster")
            {
                FrmCLS.UserRoleMasterSp = (SWOT_MFG.UserRoleMaster)Frm;
            }
            else if (ScName == "CustomerGroup")
            {
                FrmCLS.FrmCustomerGroupsp = (SWOT_MFG.FrmCustomerGroup)Frm;
            }
            else if (ScName == "CustItemMap")
            {
                FrmCLS.FrmCustItemMapSp = (SWOT_MFG.FrmCustItemMap)Frm;
            }
            else if (ScName == "CustNotSaleItemMap")
            {
                FrmCLS.FrmCustNotSaleItemMapSp = (SWOT_MFG.FrmCustNotSaleItemMap)Frm;
            }
            //else if (ScName == "AnnualTarget")
            //{
            //    FrmCLS.AnnualtargetSp = (SWOT_MFG.frmSalesAnnualTarget)Frm;
            //}

            else if (ScName == "SalesStructure")
            {
                FrmCLS.SalesStructuesp = (SWOT_MFG.FrmSalesStructue)Frm;
            }

            else if (ScName == "RG1ConsolidatedReport")
            {
                FrmCLS.RG1ConsolidatedReportSp = (SWOT_MFG.RG1ConsolidatedReport)Frm;
            }



            else if (ScName == "Incentive")
            {
                FrmCLS.IncentiveMasterSp = (SWOT_MFG.IncentiveMaster)Frm;
            }

            else if (ScName == "ArdIncentive")
            {
                FrmCLS.ARDIncentivesSp = (SWOT_MFG.FrmARDIncentives)Frm;
            }

            else if (ScName == "ChainStore")
            {
                FrmCLS.FrmChainStoreSp = (SWOT_MFG.FrmChainStore)Frm;
            }

            //else if (ScName == "ForeCast")
            //{
            //    FrmCLS.JCForeCastSp = (SWOT_MFG.JCForeCast)Frm;
            //}

            else if (ScName == "Enquiry")
            {
                FrmCLS.CustEnquirySp = (SWOT_MFG.CustEnquiry)Frm;
            }
            else if (ScName == "FeasiablityStudy")
            {
                FrmCLS.FeasibilityStudySp = (SWOT_MFG.FeasibilityStudy)Frm;
            }
            else if (ScName == "CostEstimation")
            {
                FrmCLS.FrmCostEstimationSp = (SWOT_MFG.FrmCostEstimation)Frm;
            }
            else if (ScName == "Quotation")
            {
                FrmCLS.FrmCustomerQuotSp = (SWOT_MFG.FrmCustomerQuot)Frm;
            }
            else if (ScName == "WO")
            {
                FrmCLS.WorkOrderSp = (SWOT_MFG.WorkOrder)Frm;
            }
            else if (ScName == "WOAMND")
            {
                FrmCLS.WorkOrderAmendMentSp = (SWOT_MFG.WorkOrderAmendMent)Frm;
            }
            else if (ScName == "SchMonth")
            {
                FrmCLS.MonthlyScheduleSp = (SWOT_MFG.MonthlySchedule)Frm;
            }
            else if (ScName == "TENSCH")
            {
                FrmCLS.FrmTentativeSchSp = (SWOT_MFG.FrmTentativeSch)Frm;
            }
            else if (ScName == "Schamend")
            {
                FrmCLS.ScheduleAmendmentSp = (SWOT_MFG.ScheduleAmendment)Frm;
            }
            else if (ScName == "DespatchPlan")
            {
                FrmCLS.FrmDespatchPlanSp = (SWOT_MFG.FrmDespatchPlan)Frm;
            }
            else if (ScName == "DeliveryChallan")
            {
                FrmCLS.FrmDCSp = (SWOT_MFG.FrmDC)Frm;
            }
            else if (ScName == "Invoice")
            {
                FrmCLS.frmInvoiceSp = (SWOT_MFG.frmInvoice)Frm;
            }
            //else if (ScName == "WOInvPndRpt")
            //{
            //    FrmCLS.FrmWOInvPndRptSp = (SWOT_MFG.FrmWOInvPndRpt)Frm;
            //}

            #endregion


            #region Purchase

            /***** MASTER ********/
            else if (ScName == "Vendor")
            {
                FrmCLS.FrmVendorsp = (SWOT_MFG.FrmVendor)Frm;
            }

            else if (ScName == "ComponentsVsSupplier")
            {
                FrmCLS.FrmComponentVsSupplierSp = (SWOT_MFG.FrmComponentVsSupplier)Frm;
            }


            else if (ScName == "ServicePo")
            {
                FrmCLS.FrmServicePosp = (SWOT_MFG.FrmServicePo)Frm;
            }
            else if (ScName == "SubOper")
            {
                FrmCLS.FrmSubconOprMapSp = (SWOT_MFG.FrmSubconOprMap)Frm;
            }

            else if (ScName == "Service")
            {
                FrmCLS.FrmServiceMasterSp = (SWOT_MFG.FrmServiceMaster)Frm;
            }



            else if (ScName == "ItemDetails")
            {
                FrmCLS.FrmItemDetailssp = (SWOT_MFG.FrmItemDetails)Frm;
            }
            //else if (ScName == "GroupMaster")
            //{
            //    FrmCLS.FrmGroupMasterSp = (SWOT_MFG.FrmGroupMaster)Frm;
            //}


            else if (ScName == "SubGroupMaster")
            {
                FrmCLS.FrmSubGroupMasterSp = (SWOT_MFG.FrmSubGroupMaster)Frm;
            }

            else if (ScName == "MainGroupMaster")
            {
                FrmCLS.FrmMainGroupMasterSp = (SWOT_MFG.FrmMainGroupMaster)Frm;
            }

            else if (ScName == "SupMat")
            {
                FrmCLS.FrmVendorItemMapsp = (SWOT_MFG.FrmVendorItemMap)Frm;
            }

            else if (ScName == "ItemConversionMapping")
            {
                FrmCLS.FrmItemConversionMapSp = (SWOT_MFG.FrmItemConversionMap)Frm;
            }

             /***** TRANSACTION ********/
            else if (ScName == "Purchase")
            {
                FrmCLS.FrmPurIndentsp = (SWOT_MFG.FrmPurIndent)Frm;
            }
            else if (ScName == "POSupplier")
            {
                FrmCLS.FrmPOSuppliersp = (SWOT_MFG.FrmPOSupplier)Frm;
            }
            else if (ScName == "SupEnquiry")
            {
                FrmCLS.FrmSupEnqsp = (SWOT_MFG.FrmSupEnq)Frm;
            }
            else if (ScName == "SupplierQuotation")
            {
                FrmCLS.FrmSupQuotsp = (SWOT_MFG.FrmSupQuot)Frm;
            }
            else if (ScName == "SuppPOAmd")
            {
                FrmCLS.FrmSuppPOAmdsp = (SWOT_MFG.FrmSuppPOAmd)Frm;
            }

            else if (ScName == "SupSch")
            {
                FrmCLS.FrmSupSchSp = (SWOT_MFG.FrmSupSch)Frm;
            }

            else if (ScName == "SupSchPoAmd")
            {
                FrmCLS.FrmSupSchPOAmdSp = (SWOT_MFG.FrmSupSchPOAmd)Frm;
            }
            else if (ScName == "POSupplierGST")
            {
                FrmCLS.FrmPOSupplierGSTsp = (SWOT_MFG.FrmPOSupplierGST)Frm;
            }

            else if (ScName == "SuppPOAmdGST")
            {
                FrmCLS.FrmSuppPOAmdGSTsp = (SWOT_MFG.FrmSuppPOAmdGST)Frm;
            }
            else if (ScName == "SCPoAmd")
            {
                FrmCLS.FrmSCPOAmdSp = (SWOT_MFG.FrmSCPOAmd)Frm;
            }
            else if (ScName == "SubPoSch")
            {
                FrmCLS.FrmSubConPoSchSp = (SWOT_MFG.FrmSubConPoSch)Frm;
            }

            else if (ScName == "SupQuptComp")
            {
                FrmCLS.FrmSuppQuotComparSp = (SWOT_MFG.FrmSuppQuotCompar)Frm;
            }


            else if (ScName == "SCPo")
            {
                FrmCLS.FrmSCPOSp = (SWOT_MFG.FrmSCPO)Frm;
            }

            else if (ScName == "SubPoSchAmd")
            {
                FrmCLS.SubConPoSchAmdsp = (SWOT_MFG.FrmSubConPoSchAmd)Frm;
            }


            else if (ScName == "MRP")
            {
                FrmCLS.FrmMRPSp = (SWOT_MFG.FrmMRP)Frm;
            }

            else if (ScName == "PoSummRpt")
            {
                FrmCLS.FrmPoSummaryRptSp = (SWOT_MFG.FrmPoSummaryRpt)Frm;
            }

            else if (ScName == "PoVsGrnpend")
            {
                FrmCLS.FrmPoVsGRNPendDetailsSp = (SWOT_MFG.FrmPoVsGRNPendDetails)Frm;
            }

            #endregion

            #region Machine Maintenance

            else if (ScName == "MainType")
            {
                FrmCLS.FrmMainTypesp = (SWOT_MFG.FrmMainType)Frm;
            }
            else if (ScName == "MacChkList")
            {
                FrmCLS.FrmMacChkListsp = (SWOT_MFG.FrmMacChkList)Frm;
            }
            else if (ScName == "MacChkListMap")
            {
                FrmCLS.FrmMacVsChkListMapsp = (SWOT_MFG.FrmMacVsChkListMap)Frm;
            }
            else if (ScName == "Sparelist")
            {
                FrmCLS.FrmSpareSp = (SWOT_MFG.FrmSpare)Frm;
            }
            else if (ScName == "MainReason")
            {
                FrmCLS.FrmMainReasonSp = (SWOT_MFG.FrmMainReason)Frm;
            }
            //else if (ScName == "MainSchedule")
            //{
            //    FrmCLS.FrmMaintenanceSchSp = (SWOT_MFG.FrmMaintenanceSch)Frm;
            //}
            else if (ScName == "MacBrkReq")
            {
                FrmCLS.FrmMacBrkReqSp = (SWOT_MFG.FrmMacBrkReq)Frm;
            }
            else if (ScName == "MacBrkMain")
            {
                FrmCLS.FrmMacBrkDownMainSp = (SWOT_MFG.FrmMacBrkDownMain)Frm;
            }
            else if (ScName == "MainSchConf")
            {
                FrmCLS.FrmMaintenanceScheduleConfSp = (SWOT_MFG.FrmMaintenanceScheduleConf)Frm;
            }

            #endregion

            else if (ScName == "ExpenseMapping")
            {
                FrmCLS.FrmExpenseMappingSp.ShowRecords(this);
            }
          
        }

        #endregion


        private void FrmView_Load(object sender, EventArgs e)
        {
            try
            {
                selFlag = false;
                AddListItems();
                setLblCaption();
                HEADERTEXT();
                SW.SWGridColor(GrdSearchNew);
                GrdSearchNew.ReadOnly = true;
                SW.SWRowHeaderNo(GrdSearchNew);
                    TxtSearch.Focus();
             
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmView_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar == (int)Keys.Escape)
                {
                    this.Close();
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                else if (e.KeyChar == 37)
                {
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

        private void FrmView_Activated(object sender, EventArgs e)
        {
            try
            {
                new FormBorderizer(this.Controls);
                if ((MdlAuto.tmpCarryStr != "") && (MdlAuto.tmpCarryStr != null))
                {
                    TxtSearch.Text = MdlAuto.tmpCarryStr.ToString();
                    MdlAuto.tmpCarryStr = "";
                    TxtSearch.Focus();
                    TxtSearch.DeselectAll();
                    TxtSearch.Select(TxtSearch.Text.Length, 0);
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

        protected void setLblCaption()
        {
            if (ds.Tables[0].Columns.Count >= 3)
                LblLableSearch.Text = "By " + ds.Tables[0].Columns[0].Caption + " / " + ds.Tables[0].Columns[1].Caption + " / " + ds.Tables[0].Columns[2].Caption + " ....";
            else if (ds.Tables[0].Columns.Count == 2)
                LblLableSearch.Text = "By " + ds.Tables[0].Columns[0].Caption + " / " + ds.Tables[0].Columns[1].Caption + "....";
            else if (ds.Tables[0].Columns.Count == 1)
                LblLableSearch.Text = "By " + ds.Tables[0].Columns[0].Caption +" ....";
            else
                LblLableSearch.Text = "By " + ds.Tables[0].Columns[0].Caption + " ....";
        }

        protected void AddListItems()
        {
           
            //SqlParameter[] SqlParams = new SqlParameter[11];
            //SqlParams[0] = new SqlParameter("@Search", TxtSearch.Text);
            //SqlParams[1] = new SqlParameter("@Type", MdlAuto.Type);
            //SqlParams[2] = new SqlParameter("@Condition1", MdlAuto.Sfield1);
            //SqlParams[3] = new SqlParameter("@Condition2", MdlAuto.Sfield2);
            //SqlParams[4] = new SqlParameter("@Condition3", MdlAuto.Sfield3);
            //SqlParams[5] = new SqlParameter("@Condition4", MdlAuto.Sfield4);
            //SqlParams[6] = new SqlParameter("@Condition5", MdlAuto.Sfield5);
            //SqlParams[7] = new SqlParameter("@Condition6", MdlAuto.Sfield6);
            //SqlParams[8] = new SqlParameter("@Condition7", MdlAuto.Sfield7);
            //SqlParams[9] = new SqlParameter("@Condition8", MdlAuto.Sfield8);
            //SqlParams[10] = new SqlParameter("@Condition9",MdlAuto.Sfield9);
            //ds = dblay.SWGetDataSet(MdlAuto.SpName, SqlParams);
     
            //GrdSearchNew.DataSource = ds.Tables[0];
            //if (GrdSearchNew.Rows.Count > 0)
            //{
            //    LblNoRecordFound.Visible = false;
            //}
            //else
            //{
            //    LblNoRecordFound.Visible = true;
            //}
            //TxtSearch.Focus();


            DataTable dataTable = new DataTable();
            if (ds.Tables.Count == 0)
            {
                SqlParameter[] SqlParams = new SqlParameter[11];
                SqlParams[0] = new SqlParameter("@Search", TxtSearch.Text);
                SqlParams[1] = new SqlParameter("@Type", MdlAuto.Type);
                SqlParams[2] = new SqlParameter("@Condition1", MdlAuto.Sfield1);
                SqlParams[3] = new SqlParameter("@Condition2", MdlAuto.Sfield2);
                SqlParams[4] = new SqlParameter("@Condition3", MdlAuto.Sfield3);
                SqlParams[5] = new SqlParameter("@Condition4", MdlAuto.Sfield4);
                SqlParams[6] = new SqlParameter("@Condition5", MdlAuto.Sfield5);
                SqlParams[7] = new SqlParameter("@Condition6", MdlAuto.Sfield6);
                SqlParams[8] = new SqlParameter("@Condition7", MdlAuto.Sfield7);
                SqlParams[9] = new SqlParameter("@Condition8", MdlAuto.Sfield8);
                SqlParams[10] = new SqlParameter("@Condition9", MdlAuto.Sfield9);
                ds = dblay.SWGetDataSet(MdlAuto.SpName, SqlParams);

                GrdSearchNew.DataSource = ds.Tables[0];
            }
            else
            {
                string strQuery = "";
                for (int i = 0; i < ds.Tables[0].Columns.Count; i++)
                {
                    if (i > 0 && (ds.Tables[0].Columns[i].DataType != typeof(DateTime)) && (ds.Tables[0].Columns[i].DataType != typeof(Decimal)) && (ds.Tables[0].Columns[i].DataType != typeof(Int32)) && (ds.Tables[0].Columns[i].DataType != typeof(Int64)) && (ds.Tables[0].Columns[i].DataType != typeof(int)))
                    {
                        strQuery = strQuery + " OR ";
                    }
                    if (ds.Tables[0].Columns[i].DataType != typeof(DateTime) && (ds.Tables[0].Columns[i].DataType != typeof(Decimal)) && (ds.Tables[0].Columns[i].DataType != typeof(Int32)) && (ds.Tables[0].Columns[i].DataType != typeof(Int64)) && (ds.Tables[0].Columns[i].DataType != typeof(int)))
                        strQuery = strQuery + "[" + ds.Tables[0].Columns[i].ColumnName.ToString() + "]" + " LIKE '%" + TxtSearch.Text + "%'";
                }
                dataTable = ds.Tables[0];
                var filteredTable = dataTable.Clone();
                var rows = dataTable.Select(strQuery).ToList();
                rows.ForEach(filteredTable.ImportRow);
                dataTable = filteredTable;

                GrdSearchNew.DataSource = dataTable;
            }
            if (GrdSearchNew.Rows.Count > 0)
            {
                LblNoRecordFound.Visible = false;
            }
            else
            {
                LblNoRecordFound.Visible = true;
            }
            TxtSearch.Focus();



        }

        protected void SetDispVar()
        {
            if (GrdSearchNew.Rows.Count > 0 && GrdSearchNew.SelectedCells.Count > 0)
            {
                listvar = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[0].Value);
                if (ds.Tables[0].Columns.Count >= 2)
                {
                    ListSubVar = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[1].Value);
                }
                if (ds.Tables[0].Columns.Count >= 3)
                {
                    ListSubVar1 = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[2].Value);
                }
                if (ds.Tables[0].Columns.Count >= 4)
                {
                    ListSubVar2 = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[3].Value);
                }
                if (ds.Tables[0].Columns.Count >= 5)
                {
                    ListSubVar3 = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[4].Value);
                }
                if (ds.Tables[0].Columns.Count >= 6)
                {
                    ListSubVar4 = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[5].Value);
                }
                if (ds.Tables[0].Columns.Count >= 7)
                {
                    ListSubVar5 = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[6].Value);
                }
                if (ds.Tables[0].Columns.Count >= 8)
                {
                    ListSubVar6 = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[7].Value);
                }
                if (ds.Tables[0].Columns.Count >= 9)
                {
                    ListSubVar7 = Convert.ToString(GrdSearchNew.Rows[GrdSearchNew.CurrentRow.Index].Cells[8].Value);
                }
                selFlag = true;
            }
        }

        protected void HEADERTEXT()
        {
            if (GrdSearchNew.Rows.Count > 0 && GrdSearchNew.SelectedCells.Count > 0)
                if (GrdSearchNew.SelectedCells.Count == 10)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 100;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 100;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 100;
                    }
                    if (ds.Tables[0].Columns[3].Caption != "")
                    {
                        GrdSearchNew.Columns[3].HeaderText = ds.Tables[0].Columns[3].Caption;
                        GrdSearchNew.Columns[3].Width = 100;
                    }
                    if (ds.Tables[0].Columns[4].Caption != "")
                    {
                        GrdSearchNew.Columns[4].HeaderText = ds.Tables[0].Columns[4].Caption;
                        GrdSearchNew.Columns[4].Width = 100;
                    }
                    if (ds.Tables[0].Columns[5].Caption != "")
                    {
                        GrdSearchNew.Columns[5].HeaderText = ds.Tables[0].Columns[5].Caption;
                        GrdSearchNew.Columns[5].Width = 100;
                    }
                    if (ds.Tables[0].Columns[6].Caption != "")
                    {
                        GrdSearchNew.Columns[6].HeaderText = ds.Tables[0].Columns[6].Caption;
                        GrdSearchNew.Columns[6].Width = 100;
                    }
                    if (ds.Tables[0].Columns[7].Caption != "")
                    {
                        GrdSearchNew.Columns[7].HeaderText = ds.Tables[0].Columns[7].Caption;
                        GrdSearchNew.Columns[7].Width = 100;
                    }
                    if (ds.Tables[0].Columns[8].Caption != "")
                    {
                        GrdSearchNew.Columns[8].HeaderText = ds.Tables[0].Columns[7].Caption;
                        GrdSearchNew.Columns[8].Width = 100;
                    }
                    if (ds.Tables[0].Columns[9].Caption != "")
                    {
                        GrdSearchNew.Columns[9].HeaderText = ds.Tables[0].Columns[7].Caption;
                        GrdSearchNew.Columns[9].Width = 100;
                    }
                }
                else if (GrdSearchNew.SelectedCells.Count == 9)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 100;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 100;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 100;
                    }
                    if (ds.Tables[0].Columns[3].Caption != "")
                    {
                        GrdSearchNew.Columns[3].HeaderText = ds.Tables[0].Columns[3].Caption;
                        GrdSearchNew.Columns[3].Width = 100;
                    }
                    if (ds.Tables[0].Columns[4].Caption != "")
                    {
                        GrdSearchNew.Columns[4].HeaderText = ds.Tables[0].Columns[4].Caption;
                        GrdSearchNew.Columns[4].Width = 100;
                    }
                    if (ds.Tables[0].Columns[5].Caption != "")
                    {
                        GrdSearchNew.Columns[5].HeaderText = ds.Tables[0].Columns[5].Caption;
                        GrdSearchNew.Columns[5].Width = 100;
                    }
                    if (ds.Tables[0].Columns[6].Caption != "")
                    {
                        GrdSearchNew.Columns[6].HeaderText = ds.Tables[0].Columns[6].Caption;
                        GrdSearchNew.Columns[6].Width = 100;
                    }
                    if (ds.Tables[0].Columns[7].Caption != "")
                    {
                        GrdSearchNew.Columns[7].HeaderText = ds.Tables[0].Columns[7].Caption;
                        GrdSearchNew.Columns[7].Width = 100;
                    }
                    if (ds.Tables[0].Columns[8].Caption != "")
                    {
                        GrdSearchNew.Columns[8].HeaderText = ds.Tables[0].Columns[8].Caption;
                        GrdSearchNew.Columns[8].Width = 100;
                    }
                }
                else if (GrdSearchNew.SelectedCells.Count == 8)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 100;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 100;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 100;
                    }
                    if (ds.Tables[0].Columns[3].Caption != "")
                    {
                        GrdSearchNew.Columns[3].HeaderText = ds.Tables[0].Columns[3].Caption;
                        GrdSearchNew.Columns[3].Width = 100;
                    }
                    if (ds.Tables[0].Columns[4].Caption != "")
                    {
                        GrdSearchNew.Columns[4].HeaderText = ds.Tables[0].Columns[4].Caption;
                        GrdSearchNew.Columns[4].Width = 100;
                    }
                    if (ds.Tables[0].Columns[5].Caption != "")
                    {
                        GrdSearchNew.Columns[5].HeaderText = ds.Tables[0].Columns[5].Caption;
                        GrdSearchNew.Columns[5].Width = 100;
                    }
                    if (ds.Tables[0].Columns[6].Caption != "")
                    {
                        GrdSearchNew.Columns[6].HeaderText = ds.Tables[0].Columns[6].Caption;
                        GrdSearchNew.Columns[6].Width = 100;
                    }
                    if (ds.Tables[0].Columns[7].Caption != "")
                    {
                        GrdSearchNew.Columns[7].HeaderText = ds.Tables[0].Columns[7].Caption;
                        GrdSearchNew.Columns[7].Width = 100;
                    }
                }

                else if (GrdSearchNew.SelectedCells.Count == 7)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 140;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 140;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 140;
                    }
                    if (ds.Tables[0].Columns[3].Caption != "")
                    {
                        GrdSearchNew.Columns[3].HeaderText = ds.Tables[0].Columns[3].Caption;
                        GrdSearchNew.Columns[3].Width = 140;
                    }
                    if (ds.Tables[0].Columns[4].Caption != "")
                    {
                        GrdSearchNew.Columns[4].HeaderText = ds.Tables[0].Columns[4].Caption;
                        GrdSearchNew.Columns[4].Width = 140;
                    }
                    if (ds.Tables[0].Columns[5].Caption != "")
                    {
                        GrdSearchNew.Columns[5].HeaderText = ds.Tables[0].Columns[5].Caption;
                        GrdSearchNew.Columns[5].Width = 140;
                    }
                    if (ds.Tables[0].Columns[6].Caption != "")
                    {
                        GrdSearchNew.Columns[6].HeaderText = ds.Tables[0].Columns[6].Caption;
                        GrdSearchNew.Columns[6].Width = 140;
                    }
                }
                else if (GrdSearchNew.SelectedCells.Count == 6)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 164;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 164;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 164;
                    }
                    if (ds.Tables[0].Columns[3].Caption != "")
                    {
                        GrdSearchNew.Columns[3].HeaderText = ds.Tables[0].Columns[3].Caption;
                        GrdSearchNew.Columns[3].Width = 164;
                    }
                    if (ds.Tables[0].Columns[4].Caption != "")
                    {
                        GrdSearchNew.Columns[4].HeaderText = ds.Tables[0].Columns[4].Caption;
                        GrdSearchNew.Columns[4].Width = 164;
                    }
                    if (ds.Tables[0].Columns[4].Caption != "")
                    {
                        GrdSearchNew.Columns[5].HeaderText = ds.Tables[0].Columns[5].Caption;
                        GrdSearchNew.Columns[5].Width = 164;
                    }
                }
                else if (GrdSearchNew.SelectedCells.Count == 5)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 196;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 193;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 196;
                    }
                    if (ds.Tables[0].Columns[3].Caption != "")
                    {
                        GrdSearchNew.Columns[3].HeaderText = ds.Tables[0].Columns[3].Caption;
                        GrdSearchNew.Columns[3].Width = 196;
                    }
                    if (ds.Tables[0].Columns[4].Caption != "")
                    {
                        GrdSearchNew.Columns[4].HeaderText = ds.Tables[0].Columns[4].Caption;
                        GrdSearchNew.Columns[4].Width = 196;
                    }
                }
                else if (GrdSearchNew.SelectedCells.Count == 4)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 246;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 246;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 246;
                    }
                    if (ds.Tables[0].Columns[3].Caption != "")
                    {
                        GrdSearchNew.Columns[3].HeaderText = ds.Tables[0].Columns[3].Caption;
                        GrdSearchNew.Columns[3].Width = 246;
                    }
                }

                else if (GrdSearchNew.SelectedCells.Count == 3)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 328;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 328;
                    }
                    if (ds.Tables[0].Columns[2].Caption != "")
                    {
                        GrdSearchNew.Columns[2].HeaderText = ds.Tables[0].Columns[2].Caption;
                        GrdSearchNew.Columns[2].Width = 328;
                    }
                }
                else if (GrdSearchNew.SelectedCells.Count == 2)
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 492;
                    }
                    if (ds.Tables[0].Columns[1].Caption != "")
                    {
                        GrdSearchNew.Columns[1].HeaderText = ds.Tables[0].Columns[1].Caption;
                        GrdSearchNew.Columns[1].Width = 492;
                    }
                }
                else
                {
                    if (ds.Tables[0].Columns[0].Caption != "")
                    {
                        GrdSearchNew.Columns[0].HeaderText = ds.Tables[0].Columns[0].Caption;
                        GrdSearchNew.Columns[0].Width = 492;
                    }
                }
        }

        #region ShowRecord Function

        protected void ShowRecord(Form _FrmName, string ScName)
       
        {
            if (ScName == "UserRights")
            {
                FrmCLS.UserRightsSp.ShowRecords(this);
            }
            else if (ScName == "PendingProductionEntry")
            {
                FrmCLS.PendingProductionEntrySp.ShowRecords(this);
            }
            else if (ScName == "DeliveryChallenRpt")
            {
                FrmCLS.DeliveryChallenSummaryReportSP.ShowRecords(this);
            }
            else if (ScName == "ScDcApproval")
            {
                FrmCLS.FrmScDcReturnableCopySP.ShowRecords(this);
            }
            else if (ScName == "MainMaterialCategoryMaster")
            {
                FrmCLS.MaterialCategoryMasterSP.ShowRecords(this);
            }

            else if (ScName == "CustComplaintApproval")
            {
                FrmCLS.FrmCustomerComplaintApprovalSp.ShowRecords(this);
            }
            else if (ScName == "CustomerCompliant")
            {
                FrmCLS.FrmCustomerComplaintSp.ShowRecords(this);
            }
            else if (ScName == "TaskEntry")
            {
                FrmCLS.TaskEntrySp.ShowRecords(this);
            }
            else if (ScName == "FrmPlanVsActual")
            {
                FrmCLS.FrmPlanVsActualSP.ShowRecords(this);
            }
            else if (ScName == "ITCREPORT")
            {
                FrmCLS.ITCREPORTSP.ShowRecords(this);
            }
            else if (ScName == "CustomerCompliantReport")
            {
                FrmCLS.CustCompRepSP.ShowRecords(this);
            }
            else if (ScName == "PlanRpt")
            {
                FrmCLS.FrmPlanSummaryReportSp.ShowRecords(this);
            }
            else if (ScName == "ShearingLayoutApproval")
            {
                FrmCLS.ShearingLayoutApprovalSp.ShowRecords(this);
            }

            else if (ScName == "PlanFailureRpt")
            {
                FrmCLS.FrmDespatchFailureReportSp.ShowRecords(this);
            }
            else if (ScName == "ToolBomReport")
            {
                FrmCLS.FrmToolBomReportsp.ShowRecords(this);
            }
            if (ScName == "FrmSupplierGrnSummary")
            {
                FrmCLS.FrmSupplierGrnSummarysp.ShowRecords(this);
            }
            else if (ScName == "PrdEntryIdealReport")
            {
                FrmCLS.FrmProductionEntryidealHouresReportSp.ShowRecords(this);
            }
            else if (ScName == "RejetionNewAnalysis")
            {
                FrmCLS.FrmRejectionNewAnalysisSp.ShowRecords(this);
            }
            else if (ScName == "CustomerDocumentMap")
            {
                FrmCLS.FrmCustomerVsDocumentSp.ShowRecords(this);
            }
            if (ScName == "InventoryRpt")
            {
                FrmCLS.FrmInventoryRptSP.ShowRecords(this);
            }
            if (ScName == "TentativeSchRpt")
            {
                FrmCLS.FrmTentativeSchRptSp.ShowRecords(this);
            }

            if (ScName == "InhousePpmRpt")
            {
                FrmCLS.FrmInhousePpmRptSp.ShowRecords(this);
            }

            if (ScName == "SCGrn")
            {
                FrmCLS.FrmSCGrnSp.ShowRecords(this);
            }
            else if (ScName == "DespatchPlanUpload")
            {
                FrmCLS.FrmDespatchPlanUploadSp.ShowRecords(this);
            }
            if (ScName == "FrmRFQReport")
            {
                FrmCLS.FrmRFQReportSp.ShowRecords(this);
            }
            else if (ScName == "PDIRpt")
            {
                FrmCLS.FrmPDISummaryReportSp.ShowRecords(this);
            }
            else if (ScName == "StatusApproval")
            {
                FrmCLS.FrmApprovalStatusSP.ShowRecords(this);
            }
            else if (ScName == "OpeartionWiseOpeartor")
            {
                FrmCLS.OperatorwiseOperationSp.ShowRecords(this);
            }
            else if (ScName == "CustNotSaleItemMap")
            {
                FrmCLS.FrmCustNotSaleItemMapSp.ShowRecords(this);
            }
            else if (ScName == "OperationStage")
            {
                FrmCLS.FrmOperationStageWiseReportsp.ShowRecords(this);
            }
            else if (ScName == "CashExpenses")
            {
                FrmCLS.FrmCashExpensesSp.ShowRecords(this);
            }
            else if (ScName == "ItemDrawingApproval")
            {
                FrmCLS.FrmItemDrawingAppSp.ShowRecords(this);
            }
            else if (ScName == "PurchaseScheduleSummaryRpt")
            {
                FrmCLS.FrmScheduleSummaryReportSp.ShowRecords(this);
            }
            else if (ScName == "ItemMasterTemplate")
            {
                FrmCLS.ItemMasterTemplateSp.ShowRecords(this);
            }
            else if (ScName == "FrmProductionProcessCostReport")
            {
                FrmCLS.FrmProductionProcessCostReportsp.ShowRecords(this);
            }
            else if (ScName == "ReworkItemMap")
            {
                FrmCLS.FrmReworkItemMapsp.ShowRecords(this);
            }

                
            else if (ScName == "FrmOrderAcceptance")
            {
                FrmCLS.FrmOrderAcceptancesp.ShowRecords(this);
            }
            else if (ScName == "FrmProductionProcessCost")
            {
                FrmCLS.FrmProductionProcessCostsp.ShowRecords(this);
            }
            else if (ScName == "FrmMachineHours")
            {
                FrmCLS.FrmMachineIdealHoursSP.ShowRecords(this);
            }
            else if (ScName == "ItemDrawingReport")
            {
                FrmCLS.FrmItemDrawingReportsp.ShowRecords(this);
            }
            else if (ScName == "PTRRpt")
            {
                FrmCLS.FrmPTRReportSP.ShowRecords(this);
            }
                
            else if (ScName == "FrmFinalProductIssue")
            {
                FrmCLS.FrmFinalProductIssuesp.ShowRecords(this);
            }
            else if (ScName == "FrmFianlProductRequstion")
            {
                FrmCLS.FrmFianlProductRequstionsp.ShowRecords(this);
            }
            else if (ScName == "ToolFpDash")
            {
                FrmCLS.FrmToolFlowProcessDashSP.ShowRecords(this);
            }
            else if (ScName == "CNCProdEntryNew")
            {
                FrmCLS.FrmCNCProductionEntryNewSp.ShowRecords(this);
            }

            else if (ScName == "ProdRequest")
            {
                FrmCLS.FrmProductionRequestSp.ShowRecords(this);
            }


            else if (ScName == "MaterialIssue")
            {
                FrmCLS.FrmMatIssueSp.ShowRecords(this);
            }
            else if (ScName == "Summaryrpt")
            {
                FrmCLS.SummarySp.ShowRecords(this);
            }

            else if (ScName == "JsonInvoice")
            {
                FrmCLS.FrmJsonInvoiceSp.ShowRecords(this);
            }
            else if (ScName == "ScDcVsGrnRptNew")
            {
                FrmCLS.FrmScDcVsGrnRptNewSp.ShowRecords(this);
            }
            else if (ScName == "ScheduleApproval")
            {
                FrmCLS.FrmScheduleApprovalSp.ShowRecords(this);
            }
            else if (ScName == "ItemMasterTemp")
            {
                FrmCLS.FrmItemMasterTempSP.ShowRecords(this);
            }
            else if (ScName == "InvoiceRptBellows")
            {
                FrmCLS.InvoiceReportBellowssp.ShowRecords(this);
            }
            else if (ScName == "GenerateBOM")
            {
                FrmCLS.FrmGenerateBomSP.ShowRecords(this);
            }
            else if (ScName == "ShearingReqDB")
            {
                FrmCLS.FrmShearingRequestDBsp.ShowRecords(this);
            }
            else if (ScName == "MAtCutList")
            {
                FrmCLS.FrmMaterialCutListsp.ShowRecords(this);
            }
            else if (ScName == "ManuprocessRpt")
            {
                FrmCLS.FrmMaterialStatusReportSp.ShowRecords(this);
            }
            else if (ScName == "FrmBatchNo")
            {
                FrmCLS.FrmBatchNosp.ShowRecords(this);

            }
           else if (ScName == "EnqFlowprocess")
            {
                FrmCLS.FrmFlowProcessEnquirySP.ShowRecords(this);
            }
           if (ScName == "FrmProductionEntryReports")
            {
                FrmCLS.FrmProductionEntryReportssp.ShowRecords(this);
            }
            if (ScName == "MODULEMASTER")
            {
                FrmCLS.FrmMayaModulessp.ShowRecords(this);
            }

            if (ScName == "QuantityMIS")
            {
                FrmCLS.QuantityMISSp.ShowRecords(this);
            }
            else if (ScName == "ToolFlowReport")
            {
                FrmCLS.FrmToolFlowprocessReportSp.ShowRecords(this);
            }
            else if (ScName == "PoAlternateMapping")
            {
                FrmCLS.FrmPOAlternatemappingsp.ShowRecords(this);
            }
            else if (ScName == "Employeeoperation")
            {
                FrmCLS.FrmEmployeeOperationMappingsp.ShowRecords(this);
            }
            else if (ScName == "IndentVsPORpt")
            {
                FrmCLS.IndentVsPORptsp.ShowRecords(this);
            }
            else if (ScName == "ProdEntryNew")
            {
                FrmCLS.FrmProductionEntryNewSp.ShowRecords(this);
            }
            else if (ScName == "ContactReview")
            {
                FrmCLS.FrmContactReviewSp.ShowRecords(this);
            }
            else if (ScName == "MTBFReport")
            {
                FrmCLS.FrmMTBFReportSp.ShowRecords(this);
            }
            else if (ScName == "SkillMatrixRpt")
            {
                FrmCLS.FrmSkillMatrixReportSp.ShowRecords(this);
            }

            else if (ScName == "SkillMaster")
            {
                FrmCLS.FrmSkillMasterSp.ShowRecords(this);
            }

            else if (ScName == "SkillUpdate")
            {
                FrmCLS.FrmSkillUpdateSp.ShowRecords(this);
            }

            else if (ScName == "PartContReport")
            {
                FrmCLS.FrmPartConvertionSummaryRptSp.ShowRecords(this);
            }
            else if (ScName == "ProductCost")
            {
                FrmCLS.FrmProductCostRptSp.ShowRecords(this);
            }
            else if (ScName == "PLCP")
            {
                FrmCLS.FrmPLCPSp.ShowRecords(this);
            }
            else if (ScName == "PV")
            {
                FrmCLS.FrmPVSp.ShowRecords(this);
            }
            else if (ScName == "PLCP")
            {
                FrmCLS.FrmPLCPSp.ShowRecords(this);
            }

            else if (ScName == "UpTime")
            {
                FrmCLS.FrmUpTimeReportSp.ShowRecords(this);
            }
            else if (ScName == "MaintainSchNew")
            {
                FrmCLS.FrmMaintenanceSchNewSp.ShowRecords(this);
            }
            else if (ScName == "SCInGST")
            {
                FrmCLS.SC_IncomingGSTSp.ShowRecords(this);
            }
            else if (ScName == "PlanConfirm")
            {
                FrmCLS.FrmMaintenancePlanConfirmationSp.ShowRecords(this);
            }
            else if (ScName == "MeterReadingDetails")
            {
                FrmCLS.FrmMeterReadingdetailsSp.ShowRecords(this);
            }

            else if (ScName == "MaintainAcknowl")
            {
                FrmCLS.FrmMacBrkDownMainAcknowledgeSp.ShowRecords(this);
            }
            else if (ScName == "Marketing Purchase Return")
            {
                FrmCLS.frmPurchasereturnSp.ShowRecords(this);
            }
            else if (ScName == "PrdEntry")
            {
                FrmCLS.FrmPrdEntsp.ShowRecords(this);
            }
            else if (ScName == "InOutStockMovement")
            {
                FrmCLS.InOutStockMovementSp.ShowRecords(this);
            }
            else if (ScName == "ToolPrdSummReport")
            {
                FrmCLS.FrmToolProductionSummarySp.ShowRecords(this);
            }
            else if (ScName == "ItemProductionSummary")
            {
                FrmCLS.FrmProductionItemSummaryReportSp.ShowRecords(this);
            }
            if (ScName == "PoRateAverage")
            {
                FrmCLS.PoRateAveragesp.ShowRecords(this);
            }
             if (ScName == "RECEIPTSUMMARY")
            {
                FrmCLS.ReceiptSummarySp.ShowRecords(this);
            }
            //if (ScName == "PartviceSalesAuditRpt")
            //{
            //    FrmCLS.PartviceSalesAuditRptsp.ShowRecords(this);
            //}

             if (ScName == "PartviceSalesAuditRpt")
             {
                 FrmCLS.PartviceSalesAuditRptsp.ShowRecords(this);
             }
            else if (ScName == "OperationGroup")
            {
                FrmCLS.FrmOperationGroupSp.ShowRecords(this);
            }
            else if (ScName == "ItemStockRpt")
            {
                FrmCLS.FrmItemVsStageWiseReportSp.ShowRecords(this);
            }
             else if (ScName == "FamilyMapping")
             {
                 FrmCLS.FrmFamilyMappingSp.ShowRecords(this);
             }
            else if (ScName == "ProcessDayWise")
            {
                FrmCLS.FrmProcessDayWiseMISSp.ShowRecords(this);
            }
            else if (ScName == "ReceiptReport")
            {
                FrmCLS.FrmRegisterReportSp.ShowRecords(this);
            }
            else if (ScName == "RejetionAnalysis")
            {
                FrmCLS.FrmRejectionAnalysisSp.ShowRecords(this);
            }

            else if (ScName == "PlanVsInvoice")
            {
                FrmCLS.FrmPlanVsInvoiceSp.ShowRecords(this);
            }
            else if (ScName == "SalesSummary")
            {
                FrmCLS.FrmSalesSummarySp.ShowRecords(this);
            }
            else if (ScName == "SCDc")
            {
                FrmCLS.FrmSubDcSp.ShowRecords(this);
            }
            else if (ScName == "Receipt")
            {
                FrmCLS.FrmReceiptssp.ShowRecords(this);
            }
            else if (ScName == "CostCenter")
            {
                FrmCLS.FrmCostCenterSp.ShowRecords(this);
            }
            else if (ScName == "PoAmendServiceGST")
            {
                FrmCLS.FrmServicePoAmendmentGSTSp.ShowRecords(this);
            }
            else if (ScName == "Maintainbrkdown")
            {
                FrmCLS.Maintainbrkdownsp.ShowRecords(this);
            }
            else if (ScName == "JobcardVSGRNStatus")
            {
                FrmCLS.FrmJobcardVSGRNStatusSp.ShowRecords(this);
            }
            else if (ScName == "InOutMoveRpt")
            {
                FrmCLS.InOutMoveRptSp.ShowRecords(this);
            }
            else if (ScName == "ProductionZigSummary")
            {
                FrmCLS.FrmProductionZigSummarysp.ShowRecords(this);
            }
            else if (ScName == "ToolMatReq")
            {
                FrmCLS.FrmToolMaterialReqSp.ShowRecords(this);
            }
            else if (ScName == "InstrumentGaugerpt")
            {
                FrmCLS.InstrumentGaugerptSp.ShowRecords(this);
            }
            else if (ScName == "OverAllInvoiceSummaryReport")
            {
                FrmCLS.FrmSalesMRPSp.ShowRecords(this);
            }
            else if (ScName == "WOInternal")
            {
                FrmCLS.FrmInternalWoSp.ShowRecords(this);
            }
            else if (ScName == "ToolMatIssue")
            {
                FrmCLS.FrmToolMaterialIssueSp.ShowRecords(this);
            }
            else if (ScName == "ToolProduction")
            {
                FrmCLS.FrmToolPrdEntrySp.ShowRecords(this);
            }
            else if (ScName == "BOMTemplate")
            {
                FrmCLS.FrmBOMTemplateSp.ShowRecords(this);
            }
            else if (ScName == "ToolBom")
            {
                FrmCLS.FrmToolBOMsp.ShowRecords(this);
            }
             else if (ScName == "EnquiryBOM")
             {
                 FrmCLS.FrmBomEnquirySp.ShowRecords(this);
             }
             else if (ScName == "ToolFlowProcess")
             {
                 FrmCLS.FrmToolFlowProcessDashSP.ShowRecords(this);
             }
            else if (ScName == "ServicePoGST")
            {
                FrmCLS.FrmServicePoGSTsp.ShowRecords(this);
            }
            else if (ScName == "SCPoAmdGST")
            {
                FrmCLS.FrmSCPOAmdGSTSp.ShowRecords(this);
            }
            else if (ScName == "UnApproval")
            {
                FrmCLS.FrmUnApprovedVendorMappingsp.ShowRecords(this);
            }
            else if (ScName == "ProductSubOper")
            {
                FrmCLS.FrmProdTypeVsSubconOprMapsp.ShowRecords(this);
            }
            if (ScName == "WOGST")
            {
                FrmCLS.WorkOrderGSTSp.ShowRecords(this);
            }
            if (ScName == "WOAMNDGST")
            {
                FrmCLS.WorkOrderAmendMentGSTSp.ShowRecords(this);
            }
            else if (ScName == "ProductFlow")
            {
                FrmCLS.FrmProdTypeVsFlowProcesssp.ShowRecords(this);
            }
            else if (ScName == "HUndiGrn")
            {
                FrmCLS.FrmHundiGrnEntrysp.ShowRecords(this);
            }
            else if (ScName == "PrintBar")
            {
                FrmCLS.PrintBarCodeSp.ShowRecords(this);
            }
            else if (ScName == "FlashSupplier")
            {
                FrmCLS.FrmFlashReportsp.ShowRecords(this);
            }
            else if (ScName == "SCPoGST")
            {
                FrmCLS.FrmSCPOGSTSp.ShowRecords(this);
            }

            else if (ScName == "POApproval")
            {
                FrmCLS.PurchaseOrderApprovalsp.ShowRecords(this);
            }
            else if (ScName == "MacBrkMainTool")
            {
                FrmCLS.FrmMacBrkDownMainToolsp.ShowRecords(this);
            }
            else if (ScName == "MacBrkReqTool")
            {
                FrmCLS.FrmMacBrkReqToolsp.ShowRecords(this);
            }
            else if (ScName == "MaintainSch")
            {
                FrmCLS.FrmMaintenanceSchSp.ShowRecords(this);
            }
            if (ScName == "InvoiceGST")
            {
                FrmCLS.frmInvoiceGSTsp.ShowRecords(this);
            }


            else if (ScName == "EmpAssign")
            {
                FrmCLS.FrmEmployeeAssigningSp.ShowRecords(this);
            }
            else if (ScName == "AssigningmentConfirmation")
            {
                FrmCLS.FrmAssigningmentConfirmationSp.ShowRecords(this);
            }
            else if (ScName == "MaintanenceItem")
            {
                FrmCLS.FrmMaintainsp.ShowRecords(this);
            }
            else if (ScName == "MaintainenceListItem")
            {
                FrmCLS.MaintainenceListItemSp.ShowRecords(this);
            }
            else if (ScName == "MaintainenceHistoryItem")
            {
                FrmCLS.MaintainenceHistoryItemSp.ShowRecords(this);
            }
            else if (ScName == "SCPOApproval")
            {
                FrmCLS.SubContractorApprovalSp.ShowRecords(this);
            }
            else if (ScName == "ShearingReq")
            {
                FrmCLS.FrmShearingRequestsp.ShowRecords(this);
            }
            else if (ScName == "VendorApprove")
            {
                FrmCLS.VendorApprovalSp.ShowRecords(this);
            }
            else if (ScName == "PricePanelApproval")
            {
                FrmCLS.PricepanelApprovalSp.ShowRecords(this);
            }

            else if (ScName == "IndentApproval")
            {
                FrmCLS.FrmindentAppSp.ShowRecords(this);
            }
            else if (ScName == "CaseExpApproval")
            {
                FrmCLS.FrmCashExpenseApprovalSP.ShowRecords(this);
            }
            else if (ScName == "Scrap")
            {
                FrmCLS.ScrapReportSp.ShowRecords(this);
            }


            else if (ScName == "Release")
            {
                FrmCLS.FrmReleasesp.ShowRecords(this);
            }

            else if (ScName == "ScheduleSummaryReport")
            {
                FrmCLS.FrmScheduleSummarySp.ShowRecords(this);
            }
            else if (ScName == "ServicePayableReport")
            {
                FrmCLS.ServicePayableReportsp.ShowRecords(this);
            }
            else if (ScName == "ServiceInput")
            {
                FrmCLS.ServiceRegistersp.ShowRecords(this);
            }


            else if (ScName == "SerialNoAllocation")
            {
                FrmCLS.SerialNoAllocationRptSp.ShowRecords(this);
            }

            #region Purchase

            /***** MASTER ********/
            else if (ScName == "Vendor")
            {
                FrmCLS.FrmVendorsp.ShowRecords(this);
            }

            else if (ScName == "SubOper")
            {
                FrmCLS.FrmSubconOprMapSp.ShowRecords(this);
            }

            else if (ScName == "ComponentsVsSupplier")
            {
                FrmCLS.FrmComponentVsSupplierSp.ShowRecords(this);
            }

            else if (ScName == "ChequeUsage")
            {
                FrmCLS.FrmChequeUsageReportSp.ShowRecords(this);
            }

            else if (ScName == "Item")
            {
                FrmCLS.FrmItemDetailssp.ShowRecords(this);

            }
            else if (ScName == "Service")
            {
                FrmCLS.FrmServiceMasterSp.ShowRecords(this);
            }

            else if (ScName == "ItemDetails")
            {
                FrmCLS.FrmItemDetailssp.ShowRecords(this);
            }
            else if (ScName == "SubGroupMaster")
            {
                FrmCLS.FrmSubGroupMasterSp.ShowRecords(this);
            }

            else if (ScName == "MainGroupMaster")
            {
                FrmCLS.FrmMainGroupMasterSp.ShowRecords(this);
            }




            else if (ScName == "ServicePo")
            {
                FrmCLS.FrmServicePosp.ShowRecords(this);
            }

            //else if (ScName == "GroupMaster")
            //{
            //    FrmCLS.FrmGroupMasterSp.ShowRecords(this);
            //}




            else if (ScName == "SupMat")
            {
                FrmCLS.FrmVendorItemMapsp.ShowRecords(this);
            }

            else if (ScName == "ItemConversionMapping")
            {
                FrmCLS.FrmItemConversionMapSp.ShowRecords(this);
            }

             /***** TRANSACTION ********/

            else if (ScName == "POSupplier")
            {
                FrmCLS.FrmPOSuppliersp.ShowRecords(this);
            }
            else if (ScName == "Purchase")
            {
                FrmCLS.FrmPurIndentsp.ShowRecords(this);
            }

            //else if (ScName == "SCPo")
            //{
            //    FrmCLS.FrmSCPOSp.ShowRecords(this);
            //}
            else if (ScName == "SCPoAmd")
            {
                FrmCLS.FrmSCPOAmdSp.ShowRecords(this);
            }
            else if (ScName == "POSupplierGST")
            {
                FrmCLS.FrmPOSupplierGSTsp.ShowRecords(this);
            }

            else if (ScName == "SuppPOAmdGST")
            {
                FrmCLS.FrmSuppPOAmdGSTsp.ShowRecords(this);
            }
            else if (ScName == "SupEnquiry")
            {
                FrmCLS.FrmSupEnqsp.ShowRecords(this);
            }
            else if (ScName == "SupplierQuotation")
            {
                FrmCLS.FrmSupQuotsp.ShowRecords(this);
            }
            else if (ScName == "SuppPOAmd")
            {
                FrmCLS.FrmSuppPOAmdsp.ShowRecords(this);
            }

            else if (ScName == "SupSch")
            {
                FrmCLS.FrmSupSchSp.ShowRecords(this);
            }

            else if (ScName == "SupSchPoAmd")
            {
                FrmCLS.FrmSupSchPOAmdSp.ShowRecords(this);
            }

            else if (ScName == "SubPoSch")
            {
                FrmCLS.FrmSubConPoSchSp.ShowRecords(this);
            }
            else if (ScName == "SupQuptComp")
            {
                FrmCLS.FrmSuppQuotComparSp.ShowRecords(this);
            }

            //else if (ScName == "Services")
            //{
            //    FrmCLS.FrmSerCustomerMasterSp.ShowRecords(this);
            //}
            //else if (ScName == "compliant")
            //{
            //    FrmCLS.FrmCompliantMasterSp.ShowRecords(this);
            //}
            //else if (ScName == "Dealer")
            //{
            //    FrmCLS.FrmServicesVsDealerSp.ShowRecords(this);
            //}
            //else if (ScName == "GroupMaster")
            //{
            //    FrmCLS.FrmServiceTypesp.ShowRecords(this);
            //}
            //else if (ScName == "COMPLAINTGROUP")
            //{
            //    FrmCLS.FrmComplaintGroupsp.ShowRecords(this);
            //}
            //else if (ScName == "REASONMASTER")
            //{
            //    FrmCLS.FrmReasonMastersp.ShowRecords(this);
            //}
            //else if (ScName == "PRICESERVICEPANEL")
            //{
            //    FrmCLS.FrmServicePricePanelsp.ShowRecords(this);
            //}

            else if (ScName == "SCPo")
            {
                FrmCLS.FrmSCPOSp.ShowRecords(this);
            }
            else if (ScName == "SubPoSchAmd")
            {
                FrmCLS.SubConPoSchAmdsp.ShowRecords(this);
            }

            else if (ScName == "PurchaseBudget")
            {
                FrmCLS.FrmPurIndentBudgetSp.ShowRecords(this);
            }

            //else if (ScName == "MRP")
            //{
            //    FrmCLS.FrmMRPSp.ShowRecords(this);
            //}
            //else if (ScName == "PoSummRpt")
            //{
            //    FrmCLS.FrmPoSummaryRptSp.ShowRecords(this);
            //}

            //else if (ScName == "PoVsGrnpend")
            //{
            //    FrmCLS.FrmPoVsGRNPendDetailsSp.ShowRecords(this);
            //}


            #endregion


            #region marketing

            else if (ScName == "SalesStructure")
            {
                FrmCLS.SalesStructuesp.ShowRecords(this);
            }
            else if (ScName == "CustomerGroup")
            {
                FrmCLS.FrmCustomerGroupsp.ShowRecords(this);
            }
            else if (ScName == "CustItemMap")
            {
                FrmCLS.FrmCustItemMapSp.ShowRecords(this);
            }
            //else if (ScName == "AnnualTarget")
            //{
            //    FrmCLS.AnnualtargetSp.ShowRecords(this);
            //}


            else if (ScName == "Incentive")
            {
                FrmCLS.IncentiveMasterSp.ShowRecords(this);
            }

            else if (ScName == "UserRoleMaster")
            {
                FrmCLS.UserRoleMasterSp.ShowRecords(this);
            }



            else if (ScName == "RG1ConsolidatedReport")
            {
                FrmCLS.RG1ConsolidatedReportSp.ShowRecords(this);
            }

            else if (ScName == "ArdIncentive")
            {
                FrmCLS.ARDIncentivesSp.ShowRecords(this);
            }
            else if (ScName == "ChainStore")
            {
                FrmCLS.FrmChainStoreSp.ShowRecords(this);
            }
            //else if (ScName == "ForeCast")
            //{
            //    FrmCLS.JCForeCastSp.ShowRecords(this);
            //}
            if (ScName == "Enquiry")
            {
                FrmCLS.CustEnquirySp.ShowRecords(this);
            }
            if (ScName == "FeasiablityStudy")
            {
                FrmCLS.FeasibilityStudySp.ShowRecords(this);
            }
            else if (ScName == "CostEstimation")
            {
                FrmCLS.FrmCostEstimationSp.ShowRecords(this);
            }
            if (ScName == "Quotation")
            {
                FrmCLS.FrmCustomerQuotSp.ShowRecords(this);
            }
            if (ScName == "WO")
            {
                FrmCLS.WorkOrderSp.ShowRecords(this);
            }
            if (ScName == "WOAMND")
            {
                FrmCLS.WorkOrderAmendMentSp.ShowRecords(this);
            }
            else if (ScName == "SchMonth")
            {
                FrmCLS.MonthlyScheduleSp.ShowRecords(this);
            }
            if (ScName == "TENSCH")
            {
                FrmCLS.FrmTentativeSchSp.ShowRecords(this);
            }
            else if (ScName == "Schamend")
            {
                FrmCLS.ScheduleAmendmentSp.ShowRecords(this);
            }
            if (ScName == "DespatchPlan")
            {
                FrmCLS.FrmDespatchPlanSp.ShowRecords(this);
            }
            if (ScName == "DeliveryChallan")
            {
                FrmCLS.FrmDCSp.ShowRecords(this);
            }
            if (ScName == "Invoice")
            {
                FrmCLS.frmInvoiceSp.ShowRecords(this);
            }
            //if (ScName == "WOInvPndRpt")
            //{
            //    FrmCLS.FrmWOInvPndRptSp.ShowRecords(this);
            //}

            #endregion

            #region Machine Maintenance

            else if (ScName == "MainType")
            {
                FrmCLS.FrmMainTypesp.ShowRecords(this);
            }
            else if (ScName == "MacChkList")
            {
                FrmCLS.FrmMacChkListsp.ShowRecords(this);
            }
            else if (ScName == "MacChkListMap")
            {
                FrmCLS.FrmMacVsChkListMapsp.ShowRecords(this);
            }
            else if (ScName == "Sparelist")
            {
                FrmCLS.FrmSpareSp.ShowRecords(this);
            }
            else if (ScName == "MainReason")
            {
                FrmCLS.FrmMainReasonSp.ShowRecords(this);
            }
            //else if (ScName == "MainSchedule")
            //{
            //    FrmCLS.FrmMachineMaintenanceScheduleSp.ShowRecords(this);
            //}
            else if (ScName == "MacBrkReq")
            {
                FrmCLS.FrmMacBrkReqSp.ShowRecords(this);
            }
            else if (ScName == "MacBrkMain")
            {
                FrmCLS.FrmMacBrkDownMainSp.ShowRecords(this);
            }
            else if (ScName == "MainSchConf")
            {
                FrmCLS.FrmMaintenanceScheduleConfSp.ShowRecords(this);
            }
            #endregion

            else if (ScName == "ExpenseMapping")
            {
                FrmCLS.FrmExpenseMappingSp.ShowRecords(this);
            }
        }

        #endregion

        private void TxtSearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((int)e.KeyCode == (int)Keys.Down)
                {
                    if (GrdSearchNew.Rows.Count > 0)
                    {
                        GrdSearchNew.Focus();
                        GrdSearchNew.Rows[0].Selected = true;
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
                    if (GrdSearchNew.Rows.Count > 0)
                    {
                        SetDispVar();
                        ShowRecord(this, FlagName);
                        this.Close();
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

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                AddListItems();
                HEADERTEXT();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSearch_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSearchNew.Rows.Count > 0 && e.RowIndex >= 0)
                {
                    SetDispVar();
                    ShowRecord(this, FlagName);
                    this.Close();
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

        private void GrdSearch_ColumnHeaderMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSearchNew);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSearch_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (GrdSearchNew.SelectedRows.Count > 0 && e.RowIndex >= 0)

                {
                    SetDispVar();
                    ShowRecord(this, FlagName);
                    this.Close();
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

        private void GrdSearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (Convert.ToInt32(e.KeyCode) == 13)
                {
                    SetDispVar();
                    ShowRecord(this, FlagName);
                    this.Close();
                }
                if (e.KeyCode.Equals(Keys.Escape))
                {
                    this.Close();
                }
                SW.SWRowHeaderNo(GrdSearchNew);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if ((int)e.KeyChar == (int)Keys.Escape)
                {
                    this.Close();
                }
                else
                {
                    AddListItems();
                    HEADERTEXT();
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

        private void GrdSearch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSearchNew);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmView_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.TaskManagerClosing)
            {
                con = SW.SwotConnection();
                con.Open();
                ds.Tables.Clear();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
        }



    }
}
