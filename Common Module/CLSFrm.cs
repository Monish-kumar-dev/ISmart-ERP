using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace SWOT_MFG
{
    class CLSFrm
    {
        protected SWOT_MFG.FrmSubContractorScheduleVsGrnDetails FrmSubContractorScheduleVsGrnDetails;
        public SWOT_MFG.FrmSubContractorScheduleVsGrnDetails FrmSubContractorScheduleVsGrnDetailsSP
        {
            get { return FrmSubContractorScheduleVsGrnDetails; }
            set { FrmSubContractorScheduleVsGrnDetails = value; }
        }
        protected SWOT_MFG.ShearingPlan ShearingPlan;
        public SWOT_MFG.ShearingPlan ShearingPlanSP
        {
            get { return ShearingPlan; }
            set { ShearingPlan = value; }
        }
      
        protected SWOT_MFG.IAFTDocuments IAFTDocuments;
        public SWOT_MFG.IAFTDocuments IAFTDocumentsSP
        {
            get { return IAFTDocuments; }
            set { IAFTDocuments = value; }
        }

        protected SWOT_MFG.PendingProductionEntry PendingProductionEntry;
        public SWOT_MFG.PendingProductionEntry PendingProductionEntrySp
        {
            get { return PendingProductionEntry; }
            set { PendingProductionEntry = value; }
        }
        protected SWOT_MFG.MaterialRequirementsPlanning MaterialRequirementsPlanning;
        public SWOT_MFG.MaterialRequirementsPlanning MaterialRequirementsPlanningSP
        {
            get { return MaterialRequirementsPlanning; }
            set { MaterialRequirementsPlanning = value; }
        }
        protected SWOT_MFG.DeliveryChallenSummaryReport DeliveryChallenSummaryReport;
        public SWOT_MFG.DeliveryChallenSummaryReport DeliveryChallenSummaryReportSP
        {
            get { return DeliveryChallenSummaryReport; }
            set { DeliveryChallenSummaryReport = value; }
        }
        protected SWOT_MFG.UnitVsPartMapping UnitVsPartMapping;
        public SWOT_MFG.UnitVsPartMapping UnitVsPartMappingSP
        {
            get { return UnitVsPartMapping; }
            set { UnitVsPartMapping = value; }
        }
        protected SWOT_MFG.MaterialMapping MaterialMapping;
        public SWOT_MFG.MaterialMapping MaterialMappingSP
        {
            get { return MaterialMapping; }
            set { MaterialMapping = value; }
        }
        protected SWOT_MFG.ShearingLayoutApproval ShearingLayoutApproval;
        public SWOT_MFG.ShearingLayoutApproval ShearingLayoutApprovalSp
        {
            get { return ShearingLayoutApproval; }
            set { ShearingLayoutApproval = value; }
        }

        protected SWOT_MFG.FoodDeductionRpt FoodDeductionRpt;
        public SWOT_MFG.FoodDeductionRpt FoodDeductionRptSP
        {
            get { return FoodDeductionRpt; }
            set { FoodDeductionRpt = value; }
        }

        protected SWOT_MFG.FoodDeduction FoodDeduction;
        public SWOT_MFG.FoodDeduction FoodDeductionSP
        {
            get { return FoodDeduction; }
            set { FoodDeduction = value; }
        }

        protected SWOT_MFG.Eway Eway;
        public SWOT_MFG.Eway EwaySP
        {
            get { return Eway; }
            set { Eway = value; }
        }
        protected SWOT_MFG.BatchCreation_Flow_Process BatchCreation_Flow_Process;
        public SWOT_MFG.BatchCreation_Flow_Process BatchCreation_Flow_Processsp
        {
            get { return BatchCreation_Flow_Process; }
            set { BatchCreation_Flow_Process = value; }
        }

        protected SWOT_MFG.Batch_Creation Batch_Creation;
        public SWOT_MFG.Batch_Creation Batch_CreationSP
        {
            get { return Batch_Creation; }
            set { Batch_Creation = value; }


        }
        protected SWOT_MFG.FrmScDcReturnableCopy FrmScDcReturnableCopy;
        public SWOT_MFG.FrmScDcReturnableCopy FrmScDcReturnableCopySP
        {
            get { return FrmScDcReturnableCopy; }
            set { FrmScDcReturnableCopy = value; }
        }

        protected SWOT_MFG.FrmQualityratingforVendorRams FrmQualityratingforVendorRams;
        public SWOT_MFG.FrmQualityratingforVendorRams FrmQualityratingforVendorRamsSP
        {
            get { return FrmQualityratingforVendorRams; }
            set { FrmQualityratingforVendorRams = value; }
        }

        protected SWOT_MFG.FrmSalesReturnReport FrmSalesReturnReport;
        public SWOT_MFG.FrmSalesReturnReport FrmSalesReturnReportSP
        {
            get { return FrmSalesReturnReport; }
            set { FrmSalesReturnReport = value; }
        }

        protected SWOT_MFG.FrmPlanVsActualReport FrmPlanVsActualReport;
        public SWOT_MFG.FrmPlanVsActualReport FrmPlanVsActualReportSP
        {
            get { return FrmPlanVsActualReport; }
            set { FrmPlanVsActualReport = value; }
        }


        protected SWOT_MFG.FrmCostEstimationNew FrmCostEstimationNew;
        public SWOT_MFG.FrmCostEstimationNew FrmCostEstimationNewsp
        {
            get { return FrmCostEstimationNew; }
            set { FrmCostEstimationNew = value; }
        }
        protected SWOT_MFG.FrmPlanVsActual FrmPlanVsActual;
        public SWOT_MFG.FrmPlanVsActual FrmPlanVsActualSP
        {
            get { return FrmPlanVsActual; }
            set { FrmPlanVsActual = value; }
        }

        protected SWOT_MFG.DirectGateInward DirectGateInward;
        public SWOT_MFG.DirectGateInward DirectGateInwardSp
        {
            get { return DirectGateInward; }
            set { DirectGateInward = value; }
        }
        protected SWOT_MFG.GateInwardStatusRpt GateInwardStatusRpt;
        public SWOT_MFG.GateInwardStatusRpt GateInwardStatusRptSp
        {
            get { return GateInwardStatusRpt; }
            set { GateInwardStatusRpt = value; }
        }

        protected SWOT_MFG.ITCREPORT ITCREPORT;
        public SWOT_MFG.ITCREPORT ITCREPORTSP
        {
            get { return ITCREPORT; }
            set { ITCREPORT = value; }
        }

        protected SWOT_MFG.frmModel frmModel;
        public SWOT_MFG.frmModel frmModelSP
        {
            get { return frmModel; }
            set { frmModel = value; }
        }

        protected SWOT_MFG.FrmOrderAcceptance FrmOrderAcceptance;
        public SWOT_MFG.FrmOrderAcceptance FrmOrderAcceptancesp
        {
            get { return FrmOrderAcceptance; }
            set { FrmOrderAcceptance = value; }
        }

        protected SWOT_MFG.FrmProductionProcessCostReport FrmProductionProcessCostReport;
        public SWOT_MFG.FrmProductionProcessCostReport FrmProductionProcessCostReportsp
        {
            get { return FrmProductionProcessCostReport; }
            set { FrmProductionProcessCostReport = value; }
        }

        protected SWOT_MFG.FrmProductionProcessCost FrmProductionProcessCost;
        public SWOT_MFG.FrmProductionProcessCost FrmProductionProcessCostsp
        {
            get { return FrmProductionProcessCost; }
            set { FrmProductionProcessCost = value; }
        }
        protected SWOT_MFG.FrmReworkItemMap FrmReworkItemMap;
        public SWOT_MFG.FrmReworkItemMap FrmReworkItemMapsp

        {
            get { return FrmReworkItemMap; }
            set { FrmReworkItemMap = value; }
        }


        protected SWOT_MFG.FinalProductIssueReport FinalProductIssueReport;
        public SWOT_MFG.FinalProductIssueReport FinalProductIssueReportsp
        {
            get { return FinalProductIssueReport; }
            set { FinalProductIssueReport = value; }
        }

        protected SWOT_MFG.FrmPurIndentVsPoReport FrmPurIndentVsPoReport;
        public SWOT_MFG.FrmPurIndentVsPoReport FrmPurIndentVsPoReportSp
        {
            get { return FrmPurIndentVsPoReport; }
            set { FrmPurIndentVsPoReport = value; }
        }

        protected SWOT_MFG.FrmTableDetails FrmTableDetails;
        public SWOT_MFG.FrmTableDetails FrmTableDetailssp
        {
            get { return FrmTableDetails; }
            set { FrmTableDetails = value; }
        }
        protected SWOT_MFG.FrmFinalProductReqestionReport FrmFinalProductReqestionReport;
        public SWOT_MFG.FrmFinalProductReqestionReport FrmFinalProductReqestionReportsp
        {
            get { return FrmFinalProductReqestionReport; }
            set { FrmFinalProductReqestionReport = value; }
        }

        protected SWOT_MFG.FrmMachineWorkingHours FrmMachineWorkingHours;
        public SWOT_MFG.FrmMachineWorkingHours FrmMachineWorkingHourssp
        {
            get { return FrmMachineWorkingHours; }
            set { FrmMachineWorkingHours = value; }
        }

        protected SWOT_MFG.FrmRMStock FrmRMStock;
        public SWOT_MFG.FrmRMStock FrmRMStocksp
        {
            get { return FrmRMStock; }
            set { FrmRMStock = value; }
        }
        protected SWOT_MFG.FrmPOAlternatemapping FrmPOAlternatemapping;
        public SWOT_MFG.FrmPOAlternatemapping FrmPOAlternatemappingsp
        {
            get { return FrmPOAlternatemapping; }
            set { FrmPOAlternatemapping = value; }
        }
        protected SWOT_MFG.FrmWorkInProcessStock FrmWorkInProcessStock;
        public SWOT_MFG.FrmWorkInProcessStock FrmWorkInProcessStocksp
        {
            get { return FrmWorkInProcessStock; }
            set { FrmWorkInProcessStock = value; }
        }
        protected SWOT_MFG.FrmFinalProductIssue FrmFinalProductIssue;
        public SWOT_MFG.FrmFinalProductIssue FrmFinalProductIssuesp
        {
            get { return FrmFinalProductIssue; }
            set { FrmFinalProductIssue = value; }
        }

        protected SWOT_MFG.FrmFianlProductRequstion FrmFianlProductRequstion;
        public SWOT_MFG.FrmFianlProductRequstion FrmFianlProductRequstionsp
        {
            get { return FrmFianlProductRequstion; }
            set { FrmFianlProductRequstion = value; }
        }




        protected SWOT_MFG.FrmOEEReportNew FrmOEEReportNew;
        public SWOT_MFG.FrmOEEReportNew FrmOEEReportNewsp
        {
            get { return FrmOEEReportNew; }
            set { FrmOEEReportNew = value; }
        }

        protected SWOT_MFG.FrmAttendancePunchReport FrmAttendancePunchReport;
        public SWOT_MFG.FrmAttendancePunchReport FrmAttendancePunchReportsp
        {
            get { return FrmAttendancePunchReport; }
            set { FrmAttendancePunchReport = value; }
        }

        protected SWOT_MFG.FrmQuotationReport FrmQuotationReport;
        public SWOT_MFG.FrmQuotationReport FrmQuotationReportsp
        {
            get { return FrmQuotationReport; }
            set { FrmQuotationReport = value; }
        }
        protected SWOT_MFG.FrmProductQuality FrmProductQuality;
        public SWOT_MFG.FrmProductQuality FrmProductQualitySp
        {
            get { return FrmProductQuality; }
            set { FrmProductQuality = value; }
        }

        protected SWOT_MFG.FrmReworkMaterialRequest FrmReworkMaterialRequest;
        public SWOT_MFG.FrmReworkMaterialRequest FrmReworkMaterialRequestSP
        {
            get { return FrmReworkMaterialRequest; }
            set { FrmReworkMaterialRequest = value; }
        }


        protected SWOT_MFG.FrmEnquiryReport FrmEnquiryReport;
        public SWOT_MFG.FrmEnquiryReport FrmEnquiryReportsp
        {
            get { return FrmEnquiryReport; }
            set { FrmEnquiryReport = value; }
        }
        protected SWOT_MFG.FrmBudgetReport FrmBudgetReport;
        public SWOT_MFG.FrmBudgetReport FrmBudgetReportsp
        {
            get { return FrmBudgetReport; }
            set { FrmBudgetReport = value; }
        }

        protected SWOT_MFG.FrmOutstandingBills FrmOutstandingBills;
        public SWOT_MFG.FrmOutstandingBills FrmOutstandingBillssp
        {
            get { return FrmOutstandingBills; }
            set { FrmOutstandingBills = value; }
        }
        protected SWOT_MFG.ItemMasterTempReport ItemMasterTempReport;
        public SWOT_MFG.ItemMasterTempReport ItemMasterTemplateReportSp
        {
            get { return ItemMasterTempReport; }
            set { ItemMasterTempReport = value; }
        }
        protected SWOT_MFG.FrmApprodSetup FrmApprod;
        public SWOT_MFG.FrmApprodSetup FrmApprodsp
        {
            get { return FrmApprod; }
            set { FrmApprod = value; }
        }
        protected SWOT_MFG.FrmProductionMachineVsSummary FrmProductionMachineVsSummary;
        public SWOT_MFG.FrmProductionMachineVsSummary FrmProductionMachineVsSummarysp
        {
            get { return FrmProductionMachineVsSummary; }
            set { FrmProductionMachineVsSummary = value; }
        }
        protected SWOT_MFG.FrmNonAccountsPurchaseBillApproval FrmNonAccountsPurchaseBillApproval;
        public SWOT_MFG.FrmNonAccountsPurchaseBillApproval FrmNonAccountsPurchaseBillApprovalsp
        {
            get { return FrmNonAccountsPurchaseBillApproval; }
            set { FrmNonAccountsPurchaseBillApproval = value; }
        }
        protected SWOT_MFG.FrmItemDrawingReport FrmItemDrawingReport;
        public SWOT_MFG.FrmItemDrawingReport FrmItemDrawingReportsp
        {
            get { return FrmItemDrawingReport; }
            set { FrmItemDrawingReport = value; }
        }
        protected SWOT_MFG.FrmMaterialStatusReport FrmMaterialStatusReport;
        public SWOT_MFG.FrmMaterialStatusReport FrmMaterialStatusReportSp
        {
            get { return FrmMaterialStatusReport; }
            set { FrmMaterialStatusReport = value; }
        }

        protected SWOT_MFG.FrmNPDFeasibility FrmNPDFeasibility;
        public SWOT_MFG.FrmNPDFeasibility FrmNPDFeasibilitysp
        {
            get { return FrmNPDFeasibility; }
            set { FrmNPDFeasibility = value; }
        }
        protected SWOT_MFG.FrmPurchaseBillApproval FrmPurchaseBillApproval;
        public SWOT_MFG.FrmPurchaseBillApproval FrmPurchaseBillApprovalsp
        {
            get { return FrmPurchaseBillApproval; }
            set { FrmPurchaseBillApproval = value; }
        }

        protected SWOT_MFG.FrmBatchNo FrmBatchNo;
        public SWOT_MFG.FrmBatchNo FrmBatchNosp
        {
            get { return FrmBatchNo; }
            set { FrmBatchNo = value; }
        }
        protected SWOT_MFG.FrmShearingRequestDB FrmShearingRequestDB;
        public SWOT_MFG.FrmShearingRequestDB FrmShearingRequestDBsp
        {
            get { return FrmShearingRequestDB; }
            set { FrmShearingRequestDB = value; }
        }
        protected SWOT_MFG.FrmClientMaster FrmClientMaster;
        public SWOT_MFG.FrmClientMaster FrmClientMastersp
        {
            get { return FrmClientMaster; }
            set { FrmClientMaster = value; }
        }
        protected SWOT_MFG.FrmToolFlowProcessDash FrmToolFlowProcessDash;
        public SWOT_MFG.FrmToolFlowProcessDash FrmToolFlowProcessDashSP
        {
            get { return FrmToolFlowProcessDash; }
            set { FrmToolFlowProcessDash = value; }
        }

        protected SWOT_MFG.FrmShearingProdEntryDB FrmShearingProdEntryDB;
        public SWOT_MFG.FrmShearingProdEntryDB FrmShearingProdEntryDBSp
        {
            get { return FrmShearingProdEntryDB; }
            set { FrmShearingProdEntryDB = value; }
        }

        protected SWOT_MFG.FrmProductionEntryReports FrmProductionEntryReports;
        public SWOT_MFG.FrmProductionEntryReports FrmProductionEntryReportssp
        {
            get { return FrmProductionEntryReports; }
            set { FrmProductionEntryReports = value; }
        }
        protected SWOT_MFG.FrmPartSalesRpt FrmPartSalesRpt;
        public SWOT_MFG.FrmPartSalesRpt FrmPartSalesRptsp
        {
            get { return FrmPartSalesRpt; }
            set { FrmPartSalesRpt = value; }
        }
        protected SWOT_MFG.FrmEmployeeOperationMapping FrmEmployeeOperationMapping;
        public SWOT_MFG.FrmEmployeeOperationMapping FrmEmployeeOperationMappingsp
        {
            get { return FrmEmployeeOperationMapping; }
            set { FrmEmployeeOperationMapping = value; }
        }


        protected SWOT_MFG.FrmSupplierGrnSummary FrmSupplierGrnSummary;
        public SWOT_MFG.FrmSupplierGrnSummary FrmSupplierGrnSummarysp
        {
            get { return FrmSupplierGrnSummary; }
            set { FrmSupplierGrnSummary = value; }
        }

        protected SWOT_MFG.FrmToolFlowprocessReport FrmToolFlowprocessReport;
        public SWOT_MFG.FrmToolFlowprocessReport FrmToolFlowprocessReportSp
        {
            get { return FrmToolFlowprocessReport; }
            set { FrmToolFlowprocessReport = value; }
        }
        protected SWOT_MFG.FrmToolProductionSummary FrmToolProductionSummary;
        public SWOT_MFG.FrmToolProductionSummary FrmToolProductionSummarySp
        {
            get { return FrmToolProductionSummary; }
            set { FrmToolProductionSummary = value; }
        }


        protected SWOT_MFG.QuantityMIS QuantityMIS;
        public SWOT_MFG.QuantityMIS QuantityMISSp
        {
            get { return QuantityMIS; }
            set { QuantityMIS = value; }
        }
        protected SWOT_MFG.FrmContactReview FrmContactReview;
        public SWOT_MFG.FrmContactReview FrmContactReviewSp
        {
            get { return FrmContactReview; }
            set { FrmContactReview = value; }
        }
        protected SWOT_MFG.FrmGSTPurchaseOnlineReturns FrmGSTPurchaseOnlineReturns;
        public SWOT_MFG.FrmGSTPurchaseOnlineReturns FrmGSTPurchaseOnlineReturnsSp
        {
            get { return FrmGSTPurchaseOnlineReturns; }
            set { FrmGSTPurchaseOnlineReturns = value; }
        }
        protected SWOT_MFG.FrmMaterialPlanning FrmMaterialPlanning;
        public SWOT_MFG.FrmMaterialPlanning FrmMaterialPlanningSp
        {
            get { return FrmMaterialPlanning; }
            set { FrmMaterialPlanning = value; }
        }
        protected SWOT_MFG.FrmSupplierScheduleVsGRNPendDetails FrmScheduleVsGRNPendDetails;
        public SWOT_MFG.FrmSupplierScheduleVsGRNPendDetails FrmScheduleVsGRNPendDetailsSp
        {
            get { return FrmScheduleVsGRNPendDetails; }
            set { FrmScheduleVsGRNPendDetails = value; }
        }
        protected SWOT_MFG.IndentVsPORpt IndentVsPORpt;
        public SWOT_MFG.IndentVsPORpt IndentVsPORptsp
        {
            get { return IndentVsPORpt; }
            set { IndentVsPORpt = value; }
        }
        protected SWOT_MFG.FrmInventoryRpt FrmInventoryRpt;
        public SWOT_MFG.FrmInventoryRpt FrmInventoryRptSP
        {
            get { return FrmInventoryRpt; }
            set { FrmInventoryRpt = value; }
        }


        protected SWOT_MFG.frmAutoEWB frmAutoEWB;
        public SWOT_MFG.frmAutoEWB frmAutoEWBSP
        {
            get { return frmAutoEWB; }
            set { frmAutoEWB = value; }
        }



        protected SWOT_MFG.FrmCustomerGrnVsDcReport FrmCustomerGrnVsDcReport;
        public SWOT_MFG.FrmCustomerGrnVsDcReport FrmCustomerGrnVsDcReportsp
        {
            get { return FrmCustomerGrnVsDcReport; }
            set { FrmCustomerGrnVsDcReport = value; }
        }
        protected SWOT_MFG.FinishedGoodCategory FinishedGoodCategory;
        public SWOT_MFG.FinishedGoodCategory FinishedGoodCategorysp
        {
            get { return FinishedGoodCategory; }
            set { FinishedGoodCategory = value; }
        }
        protected SWOT_MFG.FrmJobCardItemSummary FrmJobCardItemSummary;
        public SWOT_MFG.FrmJobCardItemSummary FrmJobCardItemSummarySp
        {
            get { return FrmJobCardItemSummary; }
            set { FrmJobCardItemSummary = value; }
        }
        protected SWOT_MFG.GateAlert GateAlert;
        public SWOT_MFG.GateAlert GateAlertsp
        {
            get { return GateAlert; }
            set { GateAlert = value; }
        }
        protected SWOT_MFG.FrmJobCardItemWise FrmJobCardItemWise;
        public SWOT_MFG.FrmJobCardItemWise FrmJobCardItemWiseSp
        {
            get { return FrmJobCardItemWise; }
            set { FrmJobCardItemWise = value; }
        }
        protected SWOT_MFG.FrmDayWiseInspection FrmDayWiseInspection;
        public SWOT_MFG.FrmDayWiseInspection FrmDayWiseInspectionSp
        {
            get { return FrmDayWiseInspection; }
            set { FrmDayWiseInspection = value; }
        }
        protected SWOT_MFG.FrmSalesMISRpt FrmSalesMISRpt;
        public SWOT_MFG.FrmSalesMISRpt FrmSalesMISRptSp
        {
            get { return FrmSalesMISRpt; }
            set { FrmSalesMISRpt = value; }
        }
        protected SWOT_MFG.FrmSubContractorScheduleVsDCDetails FrmScheduleVsDCDetails;
        public SWOT_MFG.FrmSubContractorScheduleVsDCDetails FrmScheduleVsDCDetailssp
        {
            get { return FrmScheduleVsDCDetails; }
            set { FrmScheduleVsDCDetails = value; }
        }
        protected SWOT_MFG.FrmProcessDayWiseMIS FrmProcessDayWiseMIS;
        public SWOT_MFG.FrmProcessDayWiseMIS FrmProcessDayWiseMISSp
        {
            get { return FrmProcessDayWiseMIS; }
            set { FrmProcessDayWiseMIS = value; }
        }
        protected SWOT_MFG.FrmOperationGroup FrmOperationGroup;
        public SWOT_MFG.FrmOperationGroup FrmOperationGroupSp
        {
            get { return FrmOperationGroup; }
            set { FrmOperationGroup = value; }
        }


        protected SWOT_MFG.FrmPlanVsInvoice FrmPlanVsInvoice;
        public SWOT_MFG.FrmPlanVsInvoice FrmPlanVsInvoiceSp
        {
            get { return FrmPlanVsInvoice; }
            set { FrmPlanVsInvoice = value; }
        }

        protected SWOT_MFG.FrmBillType FrmBillType;
        public SWOT_MFG.FrmBillType FrmBillTypesp
        {
            get { return FrmBillType; }
            set { FrmBillType = value; }
        }
        protected SWOT_MFG.FrmNonAccCreditNote FrmNonAccCreditNote;
        public SWOT_MFG.FrmNonAccCreditNote FrmNonAccCreditNotesp
        {
            get { return FrmNonAccCreditNote; }
            set { FrmNonAccCreditNote = value; }
        }
        protected SWOT_MFG.FrmNonAccontsDebitNote FrmNonAccontsDebitNote;
        public SWOT_MFG.FrmNonAccontsDebitNote FrmNonAccontsDebitNotesp
        {
            get { return FrmNonAccontsDebitNote; }
            set { FrmNonAccontsDebitNote = value; }
        }
        protected SWOT_MFG.FrmNonAccountsPurchesBillEntryGST FrmNonAccountsPurchesBillEntryGST;
        public SWOT_MFG.FrmNonAccountsPurchesBillEntryGST FrmNonAccountsPurchesBillEntryGSTsp
        {
            get { return FrmNonAccountsPurchesBillEntryGST; }
            set { FrmNonAccountsPurchesBillEntryGST = value; }
        }
        protected SWOT_MFG.FrmPendingCustomerDcNo FrmPendingCustomerDcNo;
        public SWOT_MFG.FrmPendingCustomerDcNo FrmPendingCustomerDcNosp
        {
            get { return FrmPendingCustomerDcNo; }
            set { FrmPendingCustomerDcNo = value; }
        }
        protected SWOT_MFG.FrmReceipts FrmReceipts;
        public SWOT_MFG.FrmReceipts FrmReceiptssp
        {
            get { return FrmReceipts; }
            set { FrmReceipts = value; }
        }
        protected SWOT_MFG.ArrearProcessRpt ArrearPcsRpt;
        public SWOT_MFG.ArrearProcessRpt ArrearPcsRptSp
        {
            get { return ArrearPcsRpt; }
            set { ArrearPcsRpt = value; }
        }
        protected SWOT_MFG.FrmItemWiseOpeningReport FrmItemWiseOpeningReport;
        public SWOT_MFG.FrmItemWiseOpeningReport FrmItemWiseOpeningReportsp
        {
            get { return FrmItemWiseOpeningReport; }
            set { FrmItemWiseOpeningReport = value; }
        }
        protected SWOT_MFG.FrmGeneralMaterialReq FrmGeneralMaterialReq;
        public SWOT_MFG.FrmGeneralMaterialReq FrmGeneralMaterialReqsp
        {
            get { return FrmGeneralMaterialReq; }
            set { FrmGeneralMaterialReq = value; }
        }
        protected SWOT_MFG.FrmBankStockStatement1 FrmBankStockStatement1;
        public SWOT_MFG.FrmBankStockStatement1 FrmBankStockStatement1sp
        {
            get { return FrmBankStockStatement1; }
            set { FrmBankStockStatement1 = value; }
        }
        protected SWOT_MFG.FrmGeneralMaterialVsIssue FrmGeneralMaterialVsIssue;
        public SWOT_MFG.FrmGeneralMaterialVsIssue FrmGeneralMaterialVsIssuesp
        {
            get { return FrmGeneralMaterialVsIssue; }
            set { FrmGeneralMaterialVsIssue = value; }
        }
        protected SWOT_MFG.FrmGeneralMaterialIssue FrmGeneralMaterialIssue;
        public SWOT_MFG.FrmGeneralMaterialIssue FrmGeneralMaterialIssuesp
        {
            get { return FrmGeneralMaterialIssue; }
            set { FrmGeneralMaterialIssue = value; }
        }
        protected SWOT_MFG.FrmPurchesBillEntryCapGST FrmPurchesBillEntryCapGST;
        public SWOT_MFG.FrmPurchesBillEntryCapGST FrmPurchesBillEntryCapGSTSp
        {
            get { return FrmPurchesBillEntryCapGST; }
            set { FrmPurchesBillEntryCapGST = value; }
        }
        protected SWOT_MFG.FrmInvoiceApproval InvoiceApproval;
        public SWOT_MFG.FrmInvoiceApproval InvoiceApprovalSp
        {
            get { return InvoiceApproval; }
            set { InvoiceApproval = value; }
        }
        protected SWOT_MFG.FrmMaterialDiscrepancyAdvice FrmMaterialDiscrepancyAdvice;
        public SWOT_MFG.FrmMaterialDiscrepancyAdvice FrmMaterialDiscrepancyAdviceSp
        {
            get { return FrmMaterialDiscrepancyAdvice; }
            set { FrmMaterialDiscrepancyAdvice = value; }
        }
        protected SWOT_MFG.FrmGSTOnlineReturns FrmGSTOnlineReturns;
        public SWOT_MFG.FrmGSTOnlineReturns FrmGSTOnlineReturnsSP
        {
            get { return FrmGSTOnlineReturns; }
            set { FrmGSTOnlineReturns = value; }
        }
        protected SWOT_MFG.FrmAdjusterDetails FrmAdjusterDetails;
        public SWOT_MFG.FrmAdjusterDetails FrmAdjusterDetailssp
        {
            get { return FrmAdjusterDetails; }
            set { FrmAdjusterDetails = value; }
        }
        protected SWOT_MFG.FrmMaintanenceItemList MaintainenceListItem;
        public SWOT_MFG.FrmMaintanenceItemList MaintainenceListItemSp
        {
            get { return MaintainenceListItem; }
            set { MaintainenceListItem = value; }
        }
        protected SWOT_MFG.FrmInternalWo FrmInternalWo;
        public SWOT_MFG.FrmInternalWo FrmInternalWoSp
        {
            get { return FrmInternalWo; }
            set { FrmInternalWo = value; }
        }
        protected SWOT_MFG.FrmToolMaterialIssue FrmToolMaterialIssue;
        public SWOT_MFG.FrmToolMaterialIssue FrmToolMaterialIssueSp
        {
            get { return FrmToolMaterialIssue; }
            set { FrmToolMaterialIssue = value; }
        }
        protected SWOT_MFG.FrmToolBOM FrmToolBOM;
        public SWOT_MFG.FrmToolBOM FrmToolBOMsp
        {
            get { return FrmToolBOM; }
            set { FrmToolBOM = value; }
        }

        protected SWOT_MFG.FrmToolFlowProcess FrmToolFlowProcess;
        public SWOT_MFG.FrmToolFlowProcess FrmToolFlowProcesssp
        {
            get { return FrmToolFlowProcess; }
            set { FrmToolFlowProcess = value; }
        }
        protected SWOT_MFG.FrmToolMaterialReq FrmToolMaterialReq;
        public SWOT_MFG.FrmToolMaterialReq FrmToolMaterialReqSp
        {
            get { return FrmToolMaterialReq; }
            set { FrmToolMaterialReq = value; }
        }
        protected SWOT_MFG.FrmToolPrdEntry FrmToolPrdEntry;
        public SWOT_MFG.FrmToolPrdEntry FrmToolPrdEntrySp
        {
            get { return FrmToolPrdEntry; }
            set { FrmToolPrdEntry = value; }
        }
        protected SWOT_MFG.FrmBOMTemplate FrmBOMTemplate;
        public SWOT_MFG.FrmBOMTemplate FrmBOMTemplateSp
        {
            get { return FrmBOMTemplate; }
            set { FrmBOMTemplate = value; }
        }
        protected SWOT_MFG.FrmProductionPlan FrmProductionPlan;
        public SWOT_MFG.FrmProductionPlan FrmProductionPlanSp
        {
            get { return FrmProductionPlan; }
            set { FrmProductionPlan = value; }
        }

        protected SWOT_MFG.ProductTypeSCReport ProductTypeSCReport;
        public SWOT_MFG.ProductTypeSCReport ProductTypeSCReportsp
        {
            get { return ProductTypeSCReport; }
            set { ProductTypeSCReport = value; }
        }
        protected SWOT_MFG.InvoiceSettingScreen InvoiceSettingScreen;
        public SWOT_MFG.InvoiceSettingScreen InvoiceSettingScreensp
        {
            get { return InvoiceSettingScreen; }
            set { InvoiceSettingScreen = value; }
        }
        protected SWOT_MFG.FrmSalesSummary FrmSalesSummary;
        public SWOT_MFG.FrmSalesSummary FrmSalesSummarySp
        {
            get { return FrmSalesSummary; }
            set { FrmSalesSummary = value; }
        }
        protected SWOT_MFG.FrmProductionZigSummary FrmProductionZigSummary;
        public SWOT_MFG.FrmProductionZigSummary FrmProductionZigSummarysp
        {
            get { return FrmProductionZigSummary; }
            set { FrmProductionZigSummary = value; }
        }
        protected SWOT_MFG.FrmInvoiceTopPart FrmInvoiceTopPart;
        public SWOT_MFG.FrmInvoiceTopPart FrmInvoiceTopPartSp
        {
            get { return FrmInvoiceTopPart; }
            set { FrmInvoiceTopPart = value; }
        }
        protected SWOT_MFG.FrmInvoiceItemGraph FrmInvoiceItemGraph;
        public SWOT_MFG.FrmInvoiceItemGraph FrmInvoiceItemGraphSp
        {
            get { return FrmInvoiceItemGraph; }
            set { FrmInvoiceItemGraph = value; }

        }
        protected SWOT_MFG.FrmGRNTopPart FrmGRNTopPart;
        public SWOT_MFG.FrmGRNTopPart FrmGRNTopPartSP
        {
            get { return FrmGRNTopPart; }
            set { FrmGRNTopPart = value; }
        }
        protected SWOT_MFG.FrmInvoiceTopCustomer FrmInvoiceTopCustomer;
        public SWOT_MFG.FrmInvoiceTopCustomer FrmInvoiceTopCustomerSp
        {
            get { return FrmInvoiceTopCustomer; }
            set { FrmInvoiceTopCustomer = value; }
        }
        protected SWOT_MFG.FrmProdTypeVsSubconOprMap FrmProdTypeVsSubconOprMap;
        public SWOT_MFG.FrmProdTypeVsSubconOprMap FrmProdTypeVsSubconOprMapsp
        {
            get { return FrmProdTypeVsSubconOprMap; }
            set { FrmProdTypeVsSubconOprMap = value; }
        }
        protected SWOT_MFG.FrmProdTypeVsFlowProcess FrmProdTypeVsFlowProcess;
        public SWOT_MFG.FrmProdTypeVsFlowProcess FrmProdTypeVsFlowProcesssp
        {
            get { return FrmProdTypeVsFlowProcess; }
            set { FrmProdTypeVsFlowProcess = value; }
        }
        protected SWOT_MFG.FrmPurchaseBillEntryReport FrmPurchaseBillEntryReport;
        public SWOT_MFG.FrmPurchaseBillEntryReport FrmPurchaseBillEntryReportSp
        {
            get { return FrmPurchaseBillEntryReport; }
            set { FrmPurchaseBillEntryReport = value; }
        }
        protected SWOT_MFG.FrmProductionEntry FrmProductionEntry;
        public SWOT_MFG.FrmProductionEntry FrmProductionEntrysp
        {
            get { return FrmProductionEntry; }
            set { FrmProductionEntry = value; }
        }
        protected SWOT_MFG.FrmMaintanenceBreakdown Maintainbrkdown;
        public SWOT_MFG.FrmMaintanenceBreakdown Maintainbrkdownsp
        {
            get { return Maintainbrkdown; }
            set { Maintainbrkdown = value; }
        }
        protected SWOT_MFG.WorkOrderGST WorkOrderGST;
        public SWOT_MFG.WorkOrderGST WorkOrderGSTSp
        {
            get { return WorkOrderGST; }
            set { WorkOrderGST = value; }
        }
        protected SWOT_MFG.InvoiceAsnUpload InvoiceAsnUpload;
        public SWOT_MFG.InvoiceAsnUpload InvoiceAsnUploadsp
        {
            get { return InvoiceAsnUpload; }
            set { InvoiceAsnUpload = value; }
        }
        protected SWOT_MFG.FrmElectricItemCategory ElectricItemCategory;
        public SWOT_MFG.FrmElectricItemCategory ElectricItemCategorysp
        {
            get { return ElectricItemCategory; }
            set { ElectricItemCategory = value; }
        }
        protected SWOT_MFG.FrmElectricalItemsData ElectricalItemsData;
        public SWOT_MFG.FrmElectricalItemsData ElectricalItemsDatasp
        {
            get { return ElectricalItemsData; }
            set { ElectricalItemsData = value; }
        }
        protected SWOT_MFG.FrmPartVsMachineMapping FrmPartVsMachineMapping;
        public SWOT_MFG.FrmPartVsMachineMapping FrmPartVsMachineMappingSp
        {
            get { return FrmPartVsMachineMapping; }
            set { FrmPartVsMachineMapping = value; }
        }
        protected SWOT_MFG.FrmMachineCapacityPlan FrmMachineCapacityPlan;
        public SWOT_MFG.FrmMachineCapacityPlan FrmMachineCapacityPlanSp
        {
            get { return FrmMachineCapacityPlan; }
            set { FrmMachineCapacityPlan = value; }
        }
        protected SWOT_MFG.FrmMachineLoadAnalysis FrmMachineLoadAnalysis;
        public SWOT_MFG.FrmMachineLoadAnalysis FrmMachineLoadAnalysisSp
        {
            get { return FrmMachineLoadAnalysis; }
            set { FrmMachineLoadAnalysis = value; }
        }

        protected SWOT_MFG.FrmPreDispatchInspection FrmPreDispatchInspection;
        public SWOT_MFG.FrmPreDispatchInspection FrmPreDispatchInspectionSp
        {
            get { return FrmPreDispatchInspection; }
            set { FrmPreDispatchInspection = value; }
        }

        protected SWOT_MFG.FrmElectricalParameterType ElectricalParameterType;
        public SWOT_MFG.FrmElectricalParameterType ElectricalParameterTypesp
        {
            get { return ElectricalParameterType; }
            set { ElectricalParameterType = value; }
        }

        protected SWOT_MFG.WorkOrderAmendMentGST WorkOrderAmendMentGST;
        public SWOT_MFG.WorkOrderAmendMentGST WorkOrderAmendMentGSTSp
        {
            get { return WorkOrderAmendMentGST; }
            set { WorkOrderAmendMentGST = value; }
        }
        protected SWOT_MFG.InvoiceBillSystemReport InvoiceBillSystemReport;
        public SWOT_MFG.InvoiceBillSystemReport InvoiceBillSystemReportsp
        {
            get { return InvoiceBillSystemReport; }
            set { InvoiceBillSystemReport = value; }
        }
        protected SWOT_MFG.frmInvoiceGST frmInvoiceGST;
        public SWOT_MFG.frmInvoiceGST frmInvoiceGSTsp
        {
            get { return frmInvoiceGST; }
            set { frmInvoiceGST = value; }
        }
        //protected SWOT_MFG.FrmJobcardVSGRNStatus FrmJobcardVSGRNStatus;
        //public SWOT_MFG.FrmJobcardVSGRNStatus FrmJobcardVSGRNStatusSp
        //{
        //    get { return FrmJobcardVSGRNStatus; }
        //    set { FrmJobcardVSGRNStatus = value; }
        //}
        protected SWOT_MFG.FrmJobcardVSGRNStatusNEW FrmJobcardVSGRNStatus;
        public SWOT_MFG.FrmJobcardVSGRNStatusNEW FrmJobcardVSGRNStatusSp
        {
            get { return FrmJobcardVSGRNStatus; }
            set { FrmJobcardVSGRNStatus = value; }
        }
        protected SWOT_MFG.PrintBarCode PrintBarCode;
        public SWOT_MFG.PrintBarCode PrintBarCodeSp
        {
            get { return PrintBarCode; }
            set { PrintBarCode = value; }
        }
        protected SWOT_MFG.FrmFlashReport FrmFlashReport;
        public SWOT_MFG.FrmFlashReport FrmFlashReportsp
        {
            get { return FrmFlashReport; }
            set { FrmFlashReport = value; }
        }
        protected SWOT_MFG.FrmScrapStkReConcilation FrmScrapStkReConcilation;
        public SWOT_MFG.FrmScrapStkReConcilation FrmScrapStkReConcilationSp
        {
            get { return FrmScrapStkReConcilation; }
            set { FrmScrapStkReConcilation = value; }
        }
        protected SWOT_MFG.FrmLoanCalculation LoanCalculation;
        public SWOT_MFG.FrmLoanCalculation LoanCalculationSp
        {
            get { return LoanCalculation; }
            set { LoanCalculation = value; }
        }
        protected SWOT_MFG.FrnFlashSC FrnFlashSC;
        public SWOT_MFG.FrnFlashSC FrnFlashSCSp
        {
            get { return FrnFlashSC; }
            set { FrnFlashSC = value; }
        }
        protected SWOT_MFG.InOutStockMovementRpt InOutMoveRpt;
        public SWOT_MFG.InOutStockMovementRpt InOutMoveRptSp
        {
            get { return InOutMoveRpt; }
            set { InOutMoveRpt = value; }
        }


        protected SWOT_MFG.FrmSpecialOperation SpecialOperation;
        public SWOT_MFG.FrmSpecialOperation SpecialOperationSp
        {
            get { return SpecialOperation; }
            set { SpecialOperation = value; }

        }
        protected SWOT_MFG.FrmServicePoGST FrmServicePoGST;
        public SWOT_MFG.FrmServicePoGST FrmServicePoGSTsp
        {
            get { return FrmServicePoGST; }
            set { FrmServicePoGST = value; }
        }
        protected SWOT_MFG.FrmStockTransferInsp FrmStockTransferInsp;
        public SWOT_MFG.FrmStockTransferInsp FrmStockTransferInspSp
        {
            get { return FrmStockTransferInsp; }
            set { FrmStockTransferInsp = value; }
        }
        protected SWOT_MFG.FrmGSTPopUp FrmGSTPopUp;
        public SWOT_MFG.FrmGSTPopUp SFrmGSTPopUpSp
        {
            get { return FrmGSTPopUp; }
            set { FrmGSTPopUp = value; }
        }
        protected SWOT_MFG.FrmSCPOAmdGST FrmSCPOAmdGST;
        public SWOT_MFG.FrmSCPOAmdGST FrmSCPOAmdGSTSp
        {
            get { return FrmSCPOAmdGST; }
            set { FrmSCPOAmdGST = value; }
        }

        protected SWOT_MFG.FrmSCPOGST FrmSCPOGST;
        public SWOT_MFG.FrmSCPOGST FrmSCPOGSTSp
        {
            get { return FrmSCPOGST; }
            set { FrmSCPOGST = value; }
        }

        protected SWOT_MFG.FrmInOutStockMovement InOutStockMovement;
        public SWOT_MFG.FrmInOutStockMovement InOutStockMovementSp
        {
            get { return InOutStockMovement; }
            set { InOutStockMovement = value; }
        }


        protected SWOT_MFG.PoRateAverage PoRateAverage;
        public SWOT_MFG.PoRateAverage PoRateAveragesp
        {
            get { return PoRateAverage; }
            set { PoRateAverage = value; }
        }
        protected SWOT_MFG.PartviceSalesAuditRpt PartviceSalesAuditRpt;
        public SWOT_MFG.PartviceSalesAuditRpt PartviceSalesAuditRptsp
        {
            get { return PartviceSalesAuditRpt; }
            set { PartviceSalesAuditRpt = value; }
        }
        protected SWOT_MFG.FrmQualityRatingReport FrmQualityRatingReport;
        public SWOT_MFG.FrmQualityRatingReport FrmQualityRatingReportsp
        {
            get { return FrmQualityRatingReport; }
            set { FrmQualityRatingReport = value; }
        }

        protected SWOT_MFG.FrmInstrumentGaugeRpt InstrumentGaugerpt;
        public SWOT_MFG.FrmInstrumentGaugeRpt InstrumentGaugerptSp
        {
            get { return InstrumentGaugerpt; }
            set { InstrumentGaugerpt = value; }
        }
        protected SWOT_MFG.FrmMaintainenceHistory MaintainenceHistoryItem;
        public SWOT_MFG.FrmMaintainenceHistory MaintainenceHistoryItemSp
        {
            get { return MaintainenceHistoryItem; }
            set { MaintainenceHistoryItem = value; }
        }

        protected SWOT_MFG.FrmPOSupplierGST FrmPOSupplierGST;
        public SWOT_MFG.FrmPOSupplierGST FrmPOSupplierGSTsp
        {
            get { return FrmPOSupplierGST; }
            set { FrmPOSupplierGST = value; }
        }

        protected SWOT_MFG.FrmSuppPOAmdGST FrmSuppPOAmdGST;
        public SWOT_MFG.FrmSuppPOAmdGST FrmSuppPOAmdGSTsp
        {
            get { return FrmSuppPOAmdGST; }
            set { FrmSuppPOAmdGST = value; }
        }

        protected SWOT_MFG.FrmOTCalculationNew FrmOTCalculationNew;
        public SWOT_MFG.FrmOTCalculationNew FrmOTCalculationNewsp
        {
            get { return FrmOTCalculationNew; }
            set { FrmOTCalculationNew = value; }
        }

        protected SWOT_MFG.FrmColor FrmColor;
        public SWOT_MFG.FrmColor FrmColorSp
        {
            get { return FrmColor; }
            set { FrmColor = value; }

        }
        protected SWOT_MFG.FrmLeaveEnhancement FrmLeaveEnhancement;
        public SWOT_MFG.FrmLeaveEnhancement FrmLeaveEnhancementSp
        {
            get { return FrmLeaveEnhancement; }
            set { FrmLeaveEnhancement = value; }
        }

        protected SWOT_MFG.FrmTariffHeadReport FrmTariffHeadReport;
        public SWOT_MFG.FrmTariffHeadReport FrmTariffHeadReportSp
        {
            get { return FrmTariffHeadReport; }
            set { FrmTariffHeadReport = value; }
        }
        protected SWOT_MFG.PurchaseBillTally PurchaseBillTally;
        public SWOT_MFG.PurchaseBillTally PurchaseBillTallysp
        {
            get { return PurchaseBillTally; }
            set { PurchaseBillTally = value; }
        }
        protected SWOT_MFG.FrmInvoiceJobcardtrackRpt FrmInvoiceJobcardtrackRpt;
        public SWOT_MFG.FrmInvoiceJobcardtrackRpt FrmInvoiceJobcardtrackRptSp
        {
            get { return FrmInvoiceJobcardtrackRpt; }
            set { FrmInvoiceJobcardtrackRpt = value; }
        }
        protected SWOT_MFG.FrmMacBrkDownMainTool FrmMacBrkDownMainTool;
        public SWOT_MFG.FrmMacBrkDownMainTool FrmMacBrkDownMainToolsp
        {
            get { return FrmMacBrkDownMainTool; }
            set { FrmMacBrkDownMainTool = value; }
        }
        protected SWOT_MFG.FrmGeneralMatReturn FrmGeneralMatReturn;
        public SWOT_MFG.FrmGeneralMatReturn FrmGeneralMatReturnsp
        {
            get { return FrmGeneralMatReturn; }
            set { FrmGeneralMatReturn = value; }
        }
        protected SWOT_MFG.FrmMacBrkReqTool FrmMacBrkReqTool;
        public SWOT_MFG.FrmMacBrkReqTool FrmMacBrkReqToolsp
        {
            get { return FrmMacBrkReqTool; }
            set { FrmMacBrkReqTool = value; }
        }
        protected SWOT_MFG.PurchaseRegister PurchaseRegister;
        public SWOT_MFG.PurchaseRegister PurchaseRegisterSp
        {
            get { return PurchaseRegister; }
            set { PurchaseRegister = value; }
        }
        protected SWOT_MFG.FrmOEEReport FrmOEEReport;
        public SWOT_MFG.FrmOEEReport FrmOEEReportSp
        {
            get { return FrmOEEReport; }
            set { FrmOEEReport = value; }
        }
        protected SWOT_MFG.FrmToolFamilyMaster ToolFamily;
        public SWOT_MFG.FrmToolFamilyMaster ToolFamilySp
        {
            get { return ToolFamily; }
            set { ToolFamily = value; }
        }

        protected SWOT_MFG.FrmMinStockAlertRpt FrmMinStockAlertRpt;
        public SWOT_MFG.FrmMinStockAlertRpt FrmMinStockAlertRptsp
        {
            get { return FrmMinStockAlertRpt; }
            set { FrmMinStockAlertRpt = value; }
        }
        protected SWOT_MFG.FrmHundiGrnEntry FrmHundiGrnEntry;
        public SWOT_MFG.FrmHundiGrnEntry FrmHundiGrnEntrysp
        {
            get { return FrmHundiGrnEntry; }
            set { FrmHundiGrnEntry = value; }
        }
        protected SWOT_MFG.FrmItemMasterTemp FrmItemMasterTemp;
        public SWOT_MFG.FrmItemMasterTemp FrmItemMasterTempSP
        {
            get { return FrmItemMasterTemp; }
            set { FrmItemMasterTemp = value; }
        }
        protected SWOT_MFG.FrmGenerateBom FrmGenerateBom;
        public SWOT_MFG.FrmGenerateBom FrmGenerateBomSP
        {
            get { return FrmGenerateBom; }
            set { FrmGenerateBom = value; }
        }
        protected SWOT_MFG.FrmHundiGRNReport FrmHundiGRNReport;
        public SWOT_MFG.FrmHundiGRNReport FrmHundiGRNReportSp
        {
            get { return FrmHundiGRNReport; }
            set { FrmHundiGRNReport = value; }
        }

        protected SWOT_MFG.FrmReworkMatIssue FrmReworkMatIssue;
        public SWOT_MFG.FrmReworkMatIssue FrmReworkMatIssuesp
        {
            get { return FrmReworkMatIssue; }
            set { FrmReworkMatIssue = value; }
        }
        protected SWOT_MFG.FrmPackingListNew FrmPackingListNew;
        public SWOT_MFG.FrmPackingListNew FrmPackingListNewSP
        {
            get { return FrmPackingListNew; }
            set { FrmPackingListNew = value; }
        }
        protected SWOT_MFG.FrmToolHistroyCard FrmToolHistroyCard;
        public SWOT_MFG.FrmToolHistroyCard FrmToolHistroyCardSp
        {
            get { return FrmToolHistroyCard; }
            set { FrmToolHistroyCard = value; }
        }
        protected SWOT_MFG.FrmMachineHistroyCard FrmMachineHistroyCard;
        public SWOT_MFG.FrmMachineHistroyCard FrmMachineHistroyCardSp
        {
            get { return FrmMachineHistroyCard; }
            set { FrmMachineHistroyCard = value; }
        }
        protected SWOT_MFG.FrmMaintenanceScheduleConfirmationReport FrmMaintenanceScheduleConfirmationReport;
        public SWOT_MFG.FrmMaintenanceScheduleConfirmationReport FrmMaintenanceScheduleConfirmationReportSp
        {
            get { return FrmMaintenanceScheduleConfirmationReport; }
            set { FrmMaintenanceScheduleConfirmationReport = value; }
        }
        protected SWOT_MFG.FrmGraphicalRpt FrmGraphicalRpt;
        public SWOT_MFG.FrmGraphicalRpt FrmGraphicalRptsp
        {
            get { return FrmGraphicalRpt; }
            set { FrmGraphicalRpt = value; }
        }
        protected SWOT_MFG.FrmPayElementMappingRpt FrmPayElementMappingRpt;
        public SWOT_MFG.FrmPayElementMappingRpt FrmPayElementMappingRptSP
        {
            get { return FrmPayElementMappingRpt; }
            set { FrmPayElementMappingRpt = value; }
        }

        protected SWOT_MFG.FrmCustomerGroup FrmCustomerGroup;
        public SWOT_MFG.FrmCustomerGroup FrmCustomerGroupsp
        {
            get { return FrmCustomerGroup; }
            set { FrmCustomerGroup = value; }
        }
 protected SWOT_MFG.FrmLedgerMapping LedgerMapping;
        public SWOT_MFG.FrmLedgerMapping LedgerMappingSp
        {
            get { return LedgerMapping; }
            set { LedgerMapping = value; }
        }
  
        protected SWOT_MFG.FrmRetDcGrnReport FrmRetDcGrnReport;
        public SWOT_MFG.FrmRetDcGrnReport FrmRetDcGrnReportSp
        {
            get { return FrmRetDcGrnReport; }
            set { FrmRetDcGrnReport = value; }
        }
        protected SWOT_MFG.FrmGateOutwardPendRpt FrmGateOutwardPendRpt;
        public SWOT_MFG.FrmGateOutwardPendRpt FrmGateOutwardPendRptSp
        {
            get { return FrmGateOutwardPendRpt; }
            set { FrmGateOutwardPendRpt = value; }
        }
        protected SWOT_MFG.FrmReturableDCSummaryReport FrmReturableDCSummaryReport;
        public SWOT_MFG.FrmReturableDCSummaryReport FrmReturableDCSummaryReportSp
        {
            get { return FrmReturableDCSummaryReport; }
            set { FrmReturableDCSummaryReport = value; }
        }
        protected SWOT_MFG.FrmInwardOutwardHistory FrmInwardOutwardHistory;
        public SWOT_MFG.FrmInwardOutwardHistory FrmInwardOutwardHistorySp
        {
            get { return FrmInwardOutwardHistory; }
            set { FrmInwardOutwardHistory = value; }
        }
        protected SWOT_MFG.FrmVendorReport FrmVendorReport;
        public SWOT_MFG.FrmVendorReport FrmVendorReportSp
        {
            get { return FrmVendorReport; }
            set { FrmVendorReport = value; }
        }

        protected SWOT_MFG.FrmCustStkRecon FrmCustStkRecon;
        public SWOT_MFG.FrmCustStkRecon FrmCustStkReconSp
        {
            get { return FrmCustStkRecon; }
            set { FrmCustStkRecon = value; }
        }
        protected SWOT_MFG.FrmCustStkOpening FrmCustStkOpening;
        public SWOT_MFG.FrmCustStkOpening FrmCustStkOpeningSp
        {
            get { return FrmCustStkOpening; }
            set { FrmCustStkOpening = value; }
        }
        protected SWOT_MFG.FrmStockTransfer Stockworkcenter;
        public SWOT_MFG.FrmStockTransfer StockworkcenterSp
        {
            get { return Stockworkcenter; }
            set { Stockworkcenter = value; }
        }
        protected SWOT_MFG.GRNSummaryReport GRNSummaryReport;
        public SWOT_MFG.GRNSummaryReport GRNSummaryReportSp
        {
            get { return GRNSummaryReport; }
            set { GRNSummaryReport = value; }
        }


        protected SWOT_MFG.FrmToolMaster FrmToolMaster;
        public SWOT_MFG.FrmToolMaster FrmToolMastersp
        {
            get { return FrmToolMaster; }
            set { FrmToolMaster = value; }
        }

        protected SWOT_MFG.FrmGRNGateInwardPendRpt FrmGRNGateInwardPendRpt;
        public SWOT_MFG.FrmGRNGateInwardPendRpt FrmGRNGateInwardPendRptsp
        {
            get { return FrmGRNGateInwardPendRpt; }
            set { FrmGRNGateInwardPendRpt = value; }
        }

        protected SWOT_MFG.FrmFlowProcessApproval FrmFlowProcessApproval;
        public SWOT_MFG.FrmFlowProcessApproval FrmFlowProcessApprovalSp
        {
            get { return FrmFlowProcessApproval; }
            set { FrmFlowProcessApproval = value; }
        }

        protected SWOT_MFG.FrmSubContractorApproval SubContractorApproval;
        public SWOT_MFG.FrmSubContractorApproval SubContractorApprovalSp
        {
            get { return SubContractorApproval; }
            set { SubContractorApproval = value; }
        }




        protected SWOT_MFG.FrmBOMApproval BOMApproval;
        public SWOT_MFG.FrmBOMApproval BOMApprovalSp
        {
            get { return BOMApproval; }
            set { BOMApproval = value; }
        }


        protected SWOT_MFG.FrmVendorApproval VendorApproval;
        public SWOT_MFG.FrmVendorApproval VendorApprovalSp
        {
            get { return VendorApproval; }
            set { VendorApproval = value; }
        }
        protected SWOT_MFG.PricepanelApproval PricepanelApproval;
        public SWOT_MFG.PricepanelApproval PricepanelApprovalSp
        {
            get { return PricepanelApproval; }
            set { PricepanelApproval = value; }
        }


        protected SWOT_MFG.FrmItemApproval FrmItemApproval;
        public SWOT_MFG.FrmItemApproval FrmItemApprovalSp
        {
            get { return FrmItemApproval; }
            set { FrmItemApproval = value; }
        }
        protected SWOT_MFG.FrmSubPricePanelApproval FrmSubPricePanelApproval;
        public SWOT_MFG.FrmSubPricePanelApproval FrmSubPricePanelApprovalSp
        {
            get { return FrmSubPricePanelApproval; }
            set { FrmSubPricePanelApproval = value; }
        }
        protected SWOT_MFG.FrmPurchaseRevRpt FrmPurchaseRevRpt;
        public SWOT_MFG.FrmPurchaseRevRpt FrmPurchaseRevRptSp
        {
            get { return FrmPurchaseRevRpt; }
            set { FrmPurchaseRevRpt = value; }
        }

        protected SWOT_MFG.FrmPurchaseOrderApproval PurchaseOrderApproval;
        public SWOT_MFG.FrmPurchaseOrderApproval PurchaseOrderApprovalsp
        {
            get { return PurchaseOrderApproval; }
            set { PurchaseOrderApproval = value; }
        }

        protected SWOT_MFG.FrmPurIndApp FrmindentApp;
        public SWOT_MFG.FrmPurIndApp FrmindentAppSp
        {
            get { return FrmindentApp; }
            set { FrmindentApp = value; }
        }
        protected SWOT_MFG.FrmCashExpenseApproval FrmCashExpenseApproval;
        public SWOT_MFG.FrmCashExpenseApproval FrmCashExpenseApprovalSP
        {
            get { return FrmCashExpenseApproval; }
            set { FrmCashExpenseApproval = value; }
        }
        protected SWOT_MFG.FrmRegisterReport FrmRegisterReport;
        public SWOT_MFG.FrmRegisterReport FrmRegisterReportSp
        {
            get { return FrmRegisterReport; }
            set { FrmRegisterReport = value; }
        }
        protected SWOT_MFG.FrmItemVsStageWiseReport FrmItemVsStageWiseReport;
        public SWOT_MFG.FrmItemVsStageWiseReport FrmItemVsStageWiseReportSp
        {
            get { return FrmItemVsStageWiseReport; }
            set { FrmItemVsStageWiseReport = value; }
        }

        protected SWOT_MFG.FrmRejectionAnalysis FrmRejectionAnalysis;
        public SWOT_MFG.FrmRejectionAnalysis FrmRejectionAnalysisSp
        {
            get { return FrmRejectionAnalysis; }
            set { FrmRejectionAnalysis = value; }
        }
        protected SWOT_MFG.FrmProductionEntryNew FrmProductionEntryNew;
        public SWOT_MFG.FrmProductionEntryNew FrmProductionEntryNewSp
        {
            get { return FrmProductionEntryNew; }
            set { FrmProductionEntryNew = value; }
        }


        protected SWOT_MFG.FrmProductionRevision FrmProductionRevision;
        public SWOT_MFG.FrmProductionRevision FrmProductionRevisionSp
        {
            get { return FrmProductionRevision; }
            set { FrmProductionRevision = value; }
        }

        protected SWOT_MFG.FrmRMMapping FrmRMMapping;
        public SWOT_MFG.FrmRMMapping FrmRMMappingSp
        {
            get { return FrmRMMapping; }
            set { FrmRMMapping = value; }
        }

        protected SWOT_MFG.MaterialConsumptionReport MaterialConsumptionReport;
        public SWOT_MFG.MaterialConsumptionReport MaterialConsumptionReportSp
        {
            get { return MaterialConsumptionReport; }
            set { MaterialConsumptionReport = value; }
        }
        protected SWOT_MFG.FrmItemStockTracking FrmItemStockTracking;
        public SWOT_MFG.FrmItemStockTracking FrmItemStockTrackingSp
        {
            get { return FrmItemStockTracking; }
            set { FrmItemStockTracking = value; }
        }
        protected SWOT_MFG.OverallTransactionItemwiseTracking OverallTransactionItemwiseTracking;
        public SWOT_MFG.OverallTransactionItemwiseTracking OverallTransactionItemwiseTrackingSp
        {
            get { return OverallTransactionItemwiseTracking; }
            set { OverallTransactionItemwiseTracking = value; }
        }

        protected SWOT_MFG.FrmSalesMRP FrmSalesMRP;
        public SWOT_MFG.FrmSalesMRP FrmSalesMRPSp
        {
            get { return FrmSalesMRP; }
            set { FrmSalesMRP = value; }
        }

        protected SWOT_MFG.FrmBusinessVertical FrmBusinessVertical;
        public SWOT_MFG.FrmBusinessVertical FrmBusinessVerticalSp
        {
            get { return FrmBusinessVertical; }
            set { FrmBusinessVertical = value; }
        }

        protected SWOT_MFG.FrmAmortisationSummaryRpt FrmAmortisationSummaryRpt;
        public SWOT_MFG.FrmAmortisationSummaryRpt FrmAmortisationSummaryRptSp
        {
            get { return FrmAmortisationSummaryRpt; }
            set { FrmAmortisationSummaryRpt = value; }
        }

        protected SWOT_MFG.FrmJobCardStatusDetails FrmJobCardStatusDetails;
        public SWOT_MFG.FrmJobCardStatusDetails FrmJobCardStatusDetailsSp
        {
            get { return FrmJobCardStatusDetails; }
            set { FrmJobCardStatusDetails = value; }
        }

        protected SWOT_MFG.GateOutwardRpt GateOutwardRpt;
        public SWOT_MFG.GateOutwardRpt GateOutwardRptSp
        {
            get { return GateOutwardRpt; }
            set { GateOutwardRpt = value; }
        }

        protected SWOT_MFG.FrmProductFamilyMaster FrmProductFamilyMaster;
        public SWOT_MFG.FrmProductFamilyMaster FrmProductFamilyMasterSp
        {
            get { return FrmProductFamilyMaster; }
            set { FrmProductFamilyMaster = value; }
        }

        protected SWOT_MFG.FrmGateInwardSummaryRpt FrmGateInwardSummaryRpt;
        public SWOT_MFG.FrmGateInwardSummaryRpt FrmGateInwardSummaryRptSp
        {
            get { return FrmGateInwardSummaryRpt; }
            set { FrmGateInwardSummaryRpt = value; }
        }


        protected SWOT_MFG.FrmProductCost FrmProductCost;
        public SWOT_MFG.FrmProductCost FrmProductCostSP
        {
            get { return FrmProductCost; }
            set { FrmProductCost = value; }
        }


        protected SWOT_MFG.FrmJobcardTransfer JobcardTransfer;
        public SWOT_MFG.FrmJobcardTransfer JobcardTransfersp
        {
            get { return JobcardTransfer; }
            set { JobcardTransfer = value; }
        }


        protected SWOT_MFG.FrmProductionRequest FrmProductionRequest;
        public SWOT_MFG.FrmProductionRequest FrmProductionRequestSp
        {
            get { return FrmProductionRequest; }
            set { FrmProductionRequest = value; }
        }


        protected SWOT_MFG.FrmWorkCenter FrmWorkCenter;
        public SWOT_MFG.FrmWorkCenter FrmWorkCentersp
        {
            get { return FrmWorkCenter; }
            set { FrmWorkCenter = value; }
        }

        protected SWOT_MFG.WorkCenter WorkCenter;
        public SWOT_MFG.WorkCenter WorkCentersp
        {
            get { return WorkCenter; }
            set { WorkCenter = value; }
        }

        protected SWOT_MFG.BillOfProcess BillOfProcess;
        public SWOT_MFG.BillOfProcess BillOfProcessSp
        {
            get { return BillOfProcess; }
            set { BillOfProcess = value; }
        }

        protected SWOT_MFG.frmMatMast MatMast;
        public SWOT_MFG.frmMatMast MatMastSp
        {
            get { return MatMast; }
            set { MatMast = value; }
        }



        protected SWOT_MFG.Warehouse Warehouse;
        public SWOT_MFG.Warehouse Warehousesp
        {
            get { return Warehouse; }
            set { Warehouse = value; }
        }
        protected SWOT_MFG.FrmWareHouse FrmWareHouse;
        public SWOT_MFG.FrmWareHouse FrmWareHousesp
        {
            get { return FrmWareHouse; }
            set { FrmWareHouse = value; }
        }

        protected SWOT_MFG.FrmScrapApp FrmScrapApp;
        public SWOT_MFG.FrmScrapApp FrmScrapAppsp
        {
            get { return FrmScrapApp; }
            set { FrmScrapApp = value; }
        }
        protected SWOT_MFG.FrmInOutDetails FrmInOutDetails;
        public SWOT_MFG.FrmInOutDetails FrmInOutDetailssp
        {
            get { return FrmInOutDetails; }
            set { FrmInOutDetails = value; }
        }
        protected SWOT_MFG.FrmSalaryManualAmount FrmSalaryManualAmount;
        public SWOT_MFG.FrmSalaryManualAmount FrmSalaryManualAmountSp
        {
            get { return FrmSalaryManualAmount; }
            set { FrmSalaryManualAmount = value; }
        }

        protected SWOT_MFG.FrmStockSummary FrmStockSummary;
        public SWOT_MFG.FrmStockSummary FrmStockSummarySp
        {
            get { return FrmStockSummary; }
            set { FrmStockSummary = value; }
        }

        protected SWOT_MFG.FrmStockValuation FrmStockValuation;
        public SWOT_MFG.FrmStockValuation FrmStockValuationSp
        {
            get { return FrmStockValuation; }
            set { FrmStockValuation = value; }
        }

        protected SWOT_MFG.FrmOperation FrmOperation;
        public SWOT_MFG.FrmOperation FrmOperationSp
        {
            get { return FrmOperation; }
            set { FrmOperation = value; }
        }
        protected SWOT_MFG.CaliEntryReport CaliEntryReport;
        public SWOT_MFG.CaliEntryReport CaliEntryReportSp
        {
            get { return CaliEntryReport; }
            set { CaliEntryReport = value; }
        }
        protected SWOT_MFG.SCInspRatingReport SCInspRatingReport;
        public SWOT_MFG.SCInspRatingReport SCInspRatingReportSP
        {
            get { return SCInspRatingReport; }
            set { SCInspRatingReport = value; }
        }
        protected SWOT_MFG.FrmDespatchVsInvoice FrmDespatchVsInvoice;
        public SWOT_MFG.FrmDespatchVsInvoice FrmDespatchVsInvoiceSp
        {
            get { return FrmDespatchVsInvoice; }
            set { FrmDespatchVsInvoice = value; }
        }
        protected SWOT_MFG.SC_IncomingGST SC_IncomingGST;
        public SWOT_MFG.SC_IncomingGST SC_IncomingGSTSp
        {
            get { return SC_IncomingGST; }
            set { SC_IncomingGST = value; }
        }


        protected SWOT_MFG.FrmGateOutward FrmGateOutward;
        public SWOT_MFG.FrmGateOutward FrmGateOutwardSp
        {
            get { return FrmGateOutward; }
            set { FrmGateOutward = value; }
        }
        protected SWOT_MFG.FrmScheduleSummary FrmScheduleSummary;
        public SWOT_MFG.FrmScheduleSummary FrmScheduleSummarySp
        {
            get { return FrmScheduleSummary; }
            set { FrmScheduleSummary = value; }
        }
        protected SWOT_MFG.FrmFgStockLedger FrmFgStockLedger;
        public SWOT_MFG.FrmFgStockLedger FrmFgStockLedgerSp
        {
            get { return FrmFgStockLedger; }
            set { FrmFgStockLedger = value; }
        }
        protected SWOT_MFG.FrmSTInwardNote FrmSTInwardNote;
        public SWOT_MFG.FrmSTInwardNote FrmSTInwardNoteSp
        {
            get { return FrmSTInwardNote; }
            set { FrmSTInwardNote = value; }
        }
        protected SWOT_MFG.FrmStockOutward FrmStockOutward;
        public SWOT_MFG.FrmStockOutward FrmStockOutwardsp
        {
            get { return FrmStockOutward; }
            set { FrmStockOutward = value; }
        }
        protected SWOT_MFG.FrmRotationalShift RotationalShift;
        public SWOT_MFG.FrmRotationalShift RotationalShiftSp
        {
            get { return RotationalShift; }
            set { RotationalShift = value; }
        }
        protected SWOT_MFG.FrmSalesReturnGST FrmSalesReturnGST;
        public SWOT_MFG.FrmSalesReturnGST FrmSalesReturnGSTsp
        {
            get { return FrmSalesReturnGST; }
            set { FrmSalesReturnGST = value; }
        }
        protected SWOT_MFG.FrmSalesReturn FrmSalesReturn;
        public SWOT_MFG.FrmSalesReturn FrmSalesReturnSp
        {
            get { return FrmSalesReturn; }
            set { FrmSalesReturn = value; }
        }
        protected SWOT_MFG.FrmJobCardPrd FrmJobCardPrd;
        public SWOT_MFG.FrmJobCardPrd FrmJobCardPrdSp
        {
            get { return FrmJobCardPrd; }
            set { FrmJobCardPrd = value; }
        }
        protected SWOT_MFG.FrmMaterialCost FrmMaterialCost;
        public SWOT_MFG.FrmMaterialCost FrmMaterialCostSP
        {
            get { return FrmMaterialCost; }
            set { FrmMaterialCost = value; }
        }
        protected SWOT_MFG.FrmQualityControl FrmQualityControl;
        public SWOT_MFG.FrmQualityControl FrmQualityControlSp
        {
            get { return FrmQualityControl; }
            set { FrmQualityControl = value; }
        }
        protected SWOT_MFG.FrmMachineCost FrmMachineCost;
        public SWOT_MFG.FrmMachineCost FrmMachineCostSp
        {
            get { return FrmMachineCost; }
            set { FrmMachineCost = value; }
        }
        protected SWOT_MFG.FrmReport FrmReport;
        public SWOT_MFG.FrmReport FrmReportSp
        {
            get { return FrmReport; }
            set { FrmReport = value; }
        }
        protected SWOT_MFG.FrmOperationWiseItemDetails FrmOperationWiseItemDetails;
        public SWOT_MFG.FrmOperationWiseItemDetails FrmOperationWiseItemDetailsSp
        {
            get { return FrmOperationWiseItemDetails; }
            set { FrmOperationWiseItemDetails = value; }
        }
        protected SWOT_MFG.FrmRepNew FrmRepNew;
        public SWOT_MFG.FrmRepNew FrmRepNewSp
        {
            get { return FrmRepNew; }
            set { FrmRepNew = value; }
        }
        protected SWOT_MFG.frmTDSRpt frmTDSRpt;
        public SWOT_MFG.frmTDSRpt frmTDSRptSp
        {
            get { return frmTDSRpt; }
            set { frmTDSRpt = value; }
        }
        protected SWOT_MFG.FrmSalaryComparisionReport FrmSalaryComparisionReport;
        public SWOT_MFG.FrmSalaryComparisionReport FrmSalaryComparisionReportSp
        {
            get { return FrmSalaryComparisionReport; }
            set { FrmSalaryComparisionReport = value; }
        }
        protected SWOT_MFG.InvoiceReportNew InvoiceReportNew;
        public SWOT_MFG.InvoiceReportNew InvoiceReportNewSp
        {
            get { return InvoiceReportNew; }
            set { InvoiceReportNew = value; }
        }
        protected SWOT_MFG.InvoiceReportSales InvoiceReportSales;
        public SWOT_MFG.InvoiceReportSales InvoiceReportSalesSp
        {
            get { return InvoiceReportSales; }
            set { InvoiceReportSales = value; }
        }

        protected SWOT_MFG.WorkOrderRpt WorkOrderRpt;
        public SWOT_MFG.WorkOrderRpt WorkOrderRptSp
        {
            get { return WorkOrderRpt; }
            set { WorkOrderRpt = value; }
        }
        protected SWOT_MFG.ReleaseScreen FrmRelease;
        public SWOT_MFG.ReleaseScreen FrmReleasesp
        {
            get { return FrmRelease; }
            set { FrmRelease = value; }
        }

        protected SWOT_MFG.ServicePayableReport ServicePayableReport;
        public SWOT_MFG.ServicePayableReport ServicePayableReportsp
        {
            get { return ServicePayableReport; }
            set { ServicePayableReport = value; }
        }

        protected SWOT_MFG.ServiceRegister ServiceRegister;
        public SWOT_MFG.ServiceRegister ServiceRegistersp
        {
            get { return ServiceRegister; }
            set { ServiceRegister = value; }
        }

        protected SWOT_MFG.ScrapReport ScrapReport;
        public SWOT_MFG.ScrapReport ScrapReportSp
        {
            get { return ScrapReport; }
            set { ScrapReport = value; }
        }

        protected SWOT_MFG.OTAllocationRpt OTAllocationRpt;
        public SWOT_MFG.OTAllocationRpt OTAllocationRptSp
        {
            get { return OTAllocationRpt; }
            set { OTAllocationRpt = value; }
        }

        protected SWOT_MFG.SerialNoAllocationRpt SerialNoAllocationRpt;
        public SWOT_MFG.SerialNoAllocationRpt SerialNoAllocationRptSp
        {
            get { return SerialNoAllocationRpt; }
            set { SerialNoAllocationRpt = value; }
        }

        protected SWOT_MFG.FrmChequeUsageReport FrmChequeUsageReport;
        public SWOT_MFG.FrmChequeUsageReport FrmChequeUsageReportSp
        {
            get { return FrmChequeUsageReport; }
            set { FrmChequeUsageReport = value; }
        }

        protected SWOT_MFG.CustomerLedger CustomerLedger;
        public SWOT_MFG.CustomerLedger CustomerLedgerSp
        {
            get { return CustomerLedger; }
            set { CustomerLedger = value; }
        }
        //protected SWOT_MFG.FrmVppPayaple FrmVppPayaple;
        //public SWOT_MFG.FrmVppPayaple FrmVppPayapleSp
        //{
        //    get { return FrmVppPayaple; }
        //    set { FrmVppPayaple = value; }
        //}
        protected SWOT_MFG.ScrapLedger ScrapLedger;
        public SWOT_MFG.ScrapLedger ScrapLedgerSp
        {
            get { return ScrapLedger; }
            set { ScrapLedger = value; }
        }

        protected SWOT_MFG.RawMaterialStdPlanningReport RawMaterialStdPlanningReport;
        public SWOT_MFG.RawMaterialStdPlanningReport RawMaterialStdPlanningReportsp
        {
            get { return RawMaterialStdPlanningReport; }
            set { RawMaterialStdPlanningReport = value; }
        }
        protected SWOT_MFG.FrmMayaModules FrmMayaModules;
        public SWOT_MFG.FrmMayaModules FrmMayaModulessp
        {
            get { return FrmMayaModules; }
            set { FrmMayaModules = value; }
        }

        protected SWOT_MFG.FrmCheckRelease CheckRelease;
        public SWOT_MFG.FrmCheckRelease CheckReleaseSp
        {
            get { return CheckRelease; }
            set { CheckRelease = value; }
        }

        protected SWOT_MFG.FrmSCPOAmd FrmSCPOAmd;
        public SWOT_MFG.FrmSCPOAmd FrmSCPOAmdSp
        {
            get { return FrmSCPOAmd; }
            set { FrmSCPOAmd = value; }
        }

        protected SWOT_MFG.FrmShearingProductionRpt FrmShearingProductionRpt;
        public SWOT_MFG.FrmShearingProductionRpt FrmShearingProductionRptsp
        {
            get { return FrmShearingProductionRpt; }
            set { FrmShearingProductionRpt = value; }
        }

        protected SWOT_MFG.FrmSubConPoSchAmd SubConPoSchAmd;
        public SWOT_MFG.FrmSubConPoSchAmd SubConPoSchAmdsp
        {
            get { return SubConPoSchAmd; }
            set { SubConPoSchAmd = value; }
        }

        protected SWOT_MFG.RG1ConsolidatedReport RG1ConsolidatedReport;
        public SWOT_MFG.RG1ConsolidatedReport RG1ConsolidatedReportSp
        {
            get { return RG1ConsolidatedReport; }
            set { RG1ConsolidatedReport = value; }
        }

        protected SWOT_MFG.FrmChainStroeAnalysisReport FrmChainStroeAnalysisReport;
        public SWOT_MFG.FrmChainStroeAnalysisReport FrmChainStroeAnalysisReportSp
        {
            get { return FrmChainStroeAnalysisReport; }
            set { FrmChainStroeAnalysisReport = value; }
        }

        protected SWOT_MFG.UserRights UserRights;
        public SWOT_MFG.UserRights UserRightsSp
        {
            get { return UserRights; }
            set { UserRights = value; }
        }

        protected SWOT_MFG.FrmPTRReport FrmPTRReport;
        public SWOT_MFG.FrmPTRReport FrmPTRReportSP
        {
            get { return FrmPTRReport; }
            set { FrmPTRReport = value; }
        }

        protected SWOT_MFG.UserRoleMaster UserRoleMaster;
        public SWOT_MFG.UserRoleMaster UserRoleMasterSp
        {
            get { return UserRoleMaster; }
            set { UserRoleMaster = value; }
        }

        protected SWOT_MFG.IncentiveMaster IncentiveMaster;
        public SWOT_MFG.IncentiveMaster IncentiveMasterSp
        {
            get { return IncentiveMaster; }
            set { IncentiveMaster = value; }
        }



        protected SWOT_MFG.FrmARDIncentives ARDIncentives;
        public SWOT_MFG.FrmARDIncentives ARDIncentivesSp
        {
            get { return ARDIncentives; }
            set { ARDIncentives = value; }
        }


        protected SWOT_MFG.FrmAssetDetailRpt AssetDetail;
        public SWOT_MFG.FrmAssetDetailRpt AssetDetailsp
        {
            get { return AssetDetail; }
            set { AssetDetail = value; }
        }

        protected SWOT_MFG.CustWoItem CustWoItem;
        public SWOT_MFG.CustWoItem CustWoItemSp
        {
            get { return CustWoItem; }
            set { CustWoItem = value; }
        }
        protected SWOT_MFG.frmToolSetup frmToolSetup;
        public SWOT_MFG.frmToolSetup frmToolSetupSp
        {
            get { return frmToolSetup; }
            set { frmToolSetup = value; }
        }
        protected SWOT_MFG.FrmProductVcScMapping FrmProductVcScMapping;
        public SWOT_MFG.FrmProductVcScMapping FrmProductVcScMappingSP
        {
            get { return FrmProductVcScMapping; }
            set { FrmProductVcScMapping = value; }
        }
        protected SWOT_MFG.FrmQuotationPreparation FrmQuotationPreparation;
        public SWOT_MFG.FrmQuotationPreparation FrmQuotationPreparationSp
        {
            get { return FrmQuotationPreparation; }
            set { FrmQuotationPreparation = value; }
        }
        protected SWOT_MFG.FrmProcessCostStdTransport TransportCost;
        public SWOT_MFG.FrmProcessCostStdTransport TransportCostSp
        {
            get { return TransportCost; }
            set { TransportCost = value; }
        }
        protected SWOT_MFG.OtherMaterialOpeningQty OtherMaterialOpeningQty;
        public SWOT_MFG.OtherMaterialOpeningQty OtherMaterialOpeningQtySp
        {
            get { return OtherMaterialOpeningQty; }
            set { OtherMaterialOpeningQty = value; }
        }

        protected SWOT_MFG.FrmCostofPacking FrmCostofPacking;
        public SWOT_MFG.FrmCostofPacking FrmCostofPackingSp
        {
            get { return FrmCostofPacking; }
            set { FrmCostofPacking = value; }
        }
        protected SWOT_MFG.RMMaterialOpeningQty RMMaterialOpeningQty;
        public SWOT_MFG.RMMaterialOpeningQty RMMaterialOpeningQtySp
        {
            get { return RMMaterialOpeningQty; }
            set { RMMaterialOpeningQty = value; }
        }
        #region Payroll

        /***** MASTER ********/


        protected SWOT_MFG.FrmBonus FrmBonus;
        public SWOT_MFG.FrmBonus FrmBonussp
        {
            get { return FrmBonus; }
            set { FrmBonus = value; }
        }


        protected SWOT_MFG.FrmContractWorker FrmContractWorker;
        public SWOT_MFG.FrmContractWorker FrmContractWorkersp
        {
            get { return FrmContractWorker; }
            set { FrmContractWorker = value; }
        }



        protected SWOT_MFG.FrmDepartment FrmDepartment;
        public SWOT_MFG.FrmDepartment FrmDepartmentsp
        {
            get { return FrmDepartment; }
            set { FrmDepartment = value; }
        }

        protected SWOT_MFG.FrmBataUpdations FrmBataUpdations;
        public SWOT_MFG.FrmBataUpdations FrmBataUpdationsSp
        {
            get { return FrmBataUpdations; }
            set { FrmBataUpdations = value; }
        }
        protected SWOT_MFG.FrmMobileDeduction FrmMobileDeduction;
        public SWOT_MFG.FrmMobileDeduction FrmMobileDeductionSp
        {
            get { return FrmMobileDeduction; }
            set { FrmMobileDeduction = value; }
        }

        protected SWOT_MFG.FrmDesignation FrmDesignation;
        public SWOT_MFG.FrmDesignation FrmDesignationsp
        {
            get { return FrmDesignation; }
            set { FrmDesignation = value; }
        }
        protected SWOT_MFG.FrmOTAllocation FrmOTAllocation;
        public SWOT_MFG.FrmOTAllocation FrmOTAllocationsp
        {
            get { return FrmOTAllocation; }
            set { FrmOTAllocation = value; }
        }
        protected SWOT_MFG.FrmOTConfirmation FrmOTConfirmation;
        public SWOT_MFG.FrmOTConfirmation FrmOTConfirmationsp
        {
            get { return FrmOTConfirmation; }
            set { FrmOTConfirmation = value; }
        }
        protected SWOT_MFG.FrmOTCalculation FrmOTCalculation;
        public SWOT_MFG.FrmOTCalculation FrmOTCalculationsp
        {
            get { return FrmOTCalculation; }
            set { FrmOTCalculation = value; }
        }
        protected SWOT_MFG.FrmGradeMaster FrmGradeMaster;
        public SWOT_MFG.FrmGradeMaster FrmGradeMasterSp
        {
            get { return FrmGradeMaster; }
            set { FrmGradeMaster = value; }
        }

        protected SWOT_MFG.FrmEmployeeType FrmEmployeeType;
        public SWOT_MFG.FrmEmployeeType FrmEmployeeTypeSp
        {
            get { return FrmEmployeeType; }
            set { FrmEmployeeType = value; }
        }


        protected SWOT_MFG.FrmEmployeeCategory FrmEmployeeCategory;
        public SWOT_MFG.FrmEmployeeCategory FrmEmployeeCategorySp
        {
            get { return FrmEmployeeCategory; }
            set { FrmEmployeeCategory = value; }
        }

        protected SWOT_MFG.FrmDivision FrmDivision;
        public SWOT_MFG.FrmDivision FrmDivisionSp
        {
            get { return FrmDivision; }
            set { FrmDivision = value; }
        }


        protected SWOT_MFG.FrmEmployee FrmEmployee;
        public SWOT_MFG.FrmEmployee FrmEmployeesp
        {
            get { return FrmEmployee; }
            set { FrmEmployee = value; }
        }
        protected SWOT_MFG.FrmNonWorkingSaturday FrmNonWorkingSaturday;
        public SWOT_MFG.FrmNonWorkingSaturday FrmNonWorkingSaturdaysp
        {
            get { return FrmNonWorkingSaturday; }
            set { FrmNonWorkingSaturday = value; }
        }
        protected SWOT_MFG.FrmLeaveCalender FrmLeaveCalender;
        public SWOT_MFG.FrmLeaveCalender FrmLeaveCalendersp
        {
            get { return FrmLeaveCalender; }
            set { FrmLeaveCalender = value; }
        }
        protected SWOT_MFG.FrmApprovalMaster FrmApprovalMaster;
        public SWOT_MFG.FrmApprovalMaster FrmApprovalMastersp
        {
            get { return FrmApprovalMaster; }
            set { FrmApprovalMaster = value; }
        }
        protected SWOT_MFG.FrmPayElement FrmPayElement;
        public SWOT_MFG.FrmPayElement FrmPayElementsp
        {
            get { return FrmPayElement; }
            set { FrmPayElement = value; }
        }
        protected SWOT_MFG.FrmPaySlipOrder FrmPaySlipOrder;
        public SWOT_MFG.FrmPaySlipOrder FrmPaySlipOrdersp
        {
            get { return FrmPaySlipOrder; }
            set { FrmPaySlipOrder = value; }
        }
        protected SWOT_MFG.FrmElementCalcFix FrmElementCalcFix;
        public SWOT_MFG.FrmElementCalcFix FrmElementCalcFixsp
        {
            get { return FrmElementCalcFix; }
            set { FrmElementCalcFix = value; }
        }
        protected SWOT_MFG.FrmLeaveOpening FrmLeaveOpening;
        public SWOT_MFG.FrmLeaveOpening FrmLeaveOpeningsp
        {
            get { return FrmLeaveOpening; }
            set { FrmLeaveOpening = value; }
        }
        protected SWOT_MFG.FrmLoginEmployee FrmLogEmployee;
        public SWOT_MFG.FrmLoginEmployee FrmLogEmployeesp
        {
            get { return FrmLogEmployee; }
            set { FrmLogEmployee = value; }
        }
        protected SWOT_MFG.FrmShift FrmShift;
        public SWOT_MFG.FrmShift FrmShiftsp
        {
            get { return FrmShift; }
            set { FrmShift = value; }
        }



        protected SWOT_MFG.FrmElementCondition FrmElementCondition;
        public SWOT_MFG.FrmElementCondition FrmElementConditionSp
        {
            get { return FrmElementCondition; }
            set { FrmElementCondition = value; }
        }


        protected SWOT_MFG.FrmMobileDetails FrmMobileDetails;
        public SWOT_MFG.FrmMobileDetails FrmMobileDetailsSp
        {
            get { return FrmMobileDetails; }
            set { FrmMobileDetails = value; }
        }

        protected SWOT_MFG.FrmEmpLocMap FrmEmpLocMap;
        public SWOT_MFG.FrmEmpLocMap FrmEmpLocMapSp
        {
            get { return FrmEmpLocMap; }
            set { FrmEmpLocMap = value; }
        }


        /***** TRANSACTION ********/

        protected SWOT_MFG.FrmAttendanceChange AttendanceChange;
        public SWOT_MFG.FrmAttendanceChange AttendanceChangesp
        {
            get { return AttendanceChange; }
            set { AttendanceChange = value; }
        }

        protected SWOT_MFG.RotationalShiftChange RotationalShiftChange;
        public SWOT_MFG.RotationalShiftChange RotationalShiftChangesp
        {
            get { return RotationalShiftChange; }
            set { RotationalShiftChange = value; }
        }

        protected SWOT_MFG.FrmOTEstimation FrmOTEstimation;
        public SWOT_MFG.FrmOTEstimation FrmOTEstimationsp
        {
            get { return FrmOTEstimation; }
            set { FrmOTEstimation = value; }
        }


        protected SWOT_MFG.FrmPayElementMapp FrmPayElementMapp;
        public SWOT_MFG.FrmPayElementMapp FrmPayElementMappsp
        {
            get { return FrmPayElementMapp; }
            set { FrmPayElementMapp = value; }
        }

        protected SWOT_MFG.FrmLeaveRequestEmp FrmLeaveRequestEmp;
        public SWOT_MFG.FrmLeaveRequestEmp FrmLeaveRequestEmpSp
        {
            get { return FrmLeaveRequestEmp; }
            set { FrmLeaveRequestEmp = value; }
        }
        protected SWOT_MFG.FrmPermissionRequestEmp FrmPermissionRequestEmp;
        public SWOT_MFG.FrmPermissionRequestEmp FrmPermissionRequestEmpsp
        {
            get { return FrmPermissionRequestEmp; }
            set { FrmPermissionRequestEmp = value; }
        }

        protected SWOT_MFG.FrmEmpPayEleMap FrmEmpPayEleMap;
        public SWOT_MFG.FrmEmpPayEleMap FrmEmpPayEleMapsp
        {
            get { return FrmEmpPayEleMap; }
            set { FrmEmpPayEleMap = value; }
        }
        //protected SWOT_MFG.FrmLeaveRequestEmp FrmLeaveRequest;
        //public SWOT_MFG.FrmLeaveRequestEmp FrmLeaveRequestsp
        //{
        //    get { return FrmLeaveRequest; }
        //    set { FrmLeaveRequest = value; }
        //}
        protected SWOT_MFG.FrmLoanRequest FrmLoanRequest;
        public SWOT_MFG.FrmLoanRequest FrmLoanRequestsp
        {
            get { return FrmLoanRequest; }
            set { FrmLoanRequest = value; }
        }
        protected SWOT_MFG.FrmResignationForm FrmResignationForm;
        public SWOT_MFG.FrmResignationForm FrmResignationFormsp
        {
            get { return FrmResignationForm; }
            set { FrmResignationForm = value; }
        }
        protected SWOT_MFG.FrmOverTimeRequest FrmOverTimeRequest;
        public SWOT_MFG.FrmOverTimeRequest FrmOverTimeRequestsp
        {
            get { return FrmOverTimeRequest; }
            set { FrmOverTimeRequest = value; }
        }
        protected SWOT_MFG.FrmPermissionRequest FrmPermissionRequest;
        public SWOT_MFG.FrmPermissionRequest FrmPermissionRequestsp
        {
            get { return FrmPermissionRequest; }
            set { FrmPermissionRequest = value; }
        }
        protected SWOT_MFG.FrmCreateAccount FrmCreateAccount;
        public SWOT_MFG.FrmCreateAccount FrmCreateAccountsp
        {
            get { return FrmCreateAccount; }
            set { FrmCreateAccount = value; }
        }
        protected SWOT_MFG.FrmLoanSplitUp FrmLoanSplitUp;
        public SWOT_MFG.FrmLoanSplitUp FrmLoanSplitUpsp
        {
            get { return FrmLoanSplitUp; }
            set { FrmLoanSplitUp = value; }
        }
        protected SWOT_MFG.FrmPaySlip FrmPaySlip;
        public SWOT_MFG.FrmPaySlip FrmPaySlipsp
        {
            get { return FrmPaySlip; }
            set { FrmPaySlip = value; }
        }

        protected SWOT_MFG.FrmAttendanceEntryMain FrmAttendanceEntryMain;
        public SWOT_MFG.FrmAttendanceEntryMain FrmAttendanceEntryMainsp
        {
            get { return FrmAttendanceEntryMain; }
            set { FrmAttendanceEntryMain = value; }
        }


        protected SWOT_MFG.FrmAttendance FrmAttendance;
        public SWOT_MFG.FrmAttendance FrmAttendancesp
        {
            get { return FrmAttendance; }
            set { FrmAttendance = value; }
        }

        protected SWOT_MFG.FrmLoanExemption FrmLoanExemption;
        public SWOT_MFG.FrmLoanExemption FrmLoanExemptionsp
        {
            get { return FrmLoanExemption; }
            set { FrmLoanExemption = value; }
        }

        protected SWOT_MFG.FRmReimbrusement FRmReimbrusement;
        public SWOT_MFG.FRmReimbrusement FRmReimbrusementsp
        {
            get { return FRmReimbrusement; }
            set { FRmReimbrusement = value; }
        }

        protected SWOT_MFG.FrmArrear FrmArrear;
        public SWOT_MFG.FrmArrear FrmArrearsp
        {
            get { return FrmArrear; }
            set { FrmArrear = value; }
        }

        protected SWOT_MFG.FrmFandFSett FrmFandFSett;
        public SWOT_MFG.FrmFandFSett FrmFandFSettsp
        {
            get { return FrmFandFSett; }
            set { FrmFandFSett = value; }
        }

        protected SWOT_MFG.FrmResignationApproval FrmResignationApproval;
        public SWOT_MFG.FrmResignationApproval FrmResignationApprovalsp
        {
            get { return FrmResignationApproval; }
            set { FrmResignationApproval = value; }
        }
        protected SWOT_MFG.FrmLWF FrmLWF;
        public SWOT_MFG.FrmLWF FrmLWFsp
        {
            get { return FrmLWF; }
            set { FrmLWF = value; }
        }
        #endregion

        #region Reports(PayRoll)


        protected SWOT_MFG.FrmLTAReimbrusement FrmLTAReimbrusement;
        public SWOT_MFG.FrmLTAReimbrusement FrmLTAReimbrusementsp
        {
            get { return FrmLTAReimbrusement; }
            set { FrmLTAReimbrusement = value; }
        }

        protected SWOT_MFG.SalaryProcessRpt SalaryProcessRpt;
        public SWOT_MFG.SalaryProcessRpt SalaryProcessRptSp
        {
            get { return SalaryProcessRpt; }
            set { SalaryProcessRpt = value; }
        }
        protected SWOT_MFG.FrmEsiRpt FrmEsiRpt;
        public SWOT_MFG.FrmEsiRpt FrmEsiRptSp
        {
            get { return FrmEsiRpt; }
            set { FrmEsiRpt = value; }
        }
        protected SWOT_MFG.PunchReport PunchReport;
        public SWOT_MFG.PunchReport PunchReportSp
        {
            get { return PunchReport; }
            set { PunchReport = value; }
        }

        protected SWOT_MFG.FrmPFRpt FrmPFRpt;
        public SWOT_MFG.FrmPFRpt FrmPFRptSp
        {
            get { return FrmPFRpt; }
            set { FrmPFRpt = value; }
        }

        protected SWOT_MFG.Form25Rpt Form25Rpt;
        public SWOT_MFG.Form25Rpt Form25RptSp
        {
            get { return Form25Rpt; }
            set { Form25Rpt = value; }
        }

        #endregion

        #region Purchase

        /***** MASTER ********/


        protected SWOT_MFG.FrmComponentVsSupplier FrmComponentVsSupplier;
        public SWOT_MFG.FrmComponentVsSupplier FrmComponentVsSupplierSp
        {
            get { return FrmComponentVsSupplier; }
            set { FrmComponentVsSupplier = value; }
        }
        protected SWOT_MFG.FrmCustomerComplaintApproval FrmCustomerComplaintApproval;
        public SWOT_MFG.FrmCustomerComplaintApproval FrmCustomerComplaintApprovalSp
        {
            get { return FrmCustomerComplaintApproval; }
            set { FrmCustomerComplaintApproval = value; }
        }
        protected SWOT_MFG.FrmCustomerComplaint FrmCustomerComplaint;
        public SWOT_MFG.FrmCustomerComplaint FrmCustomerComplaintSp
        {
            get { return FrmCustomerComplaint; }
            set { FrmCustomerComplaint = value; }
        }
        protected SWOT_MFG.TaskEntry TaskEntry;
        public SWOT_MFG.TaskEntry TaskEntrySp
        {
            get { return TaskEntry; }
            set { TaskEntry = value; }
        }
        protected SWOT_MFG.CustCompRep CustCompRep;
        public SWOT_MFG.CustCompRep CustCompRepSP
        {
            get { return CustCompRep; }
            set { CustCompRep = value; }
        }

        protected SWOT_MFG.FrmVendor FrmVendor;
        public SWOT_MFG.FrmVendor FrmVendorsp
        {
            get { return FrmVendor; }
            set { FrmVendor = value; }
        }
        protected SWOT_MFG.FrmSuppQuotCompar FrmSuppQuotCompar;
        public SWOT_MFG.FrmSuppQuotCompar FrmSuppQuotComparSp
        {
            get { return FrmSuppQuotCompar; }
            set { FrmSuppQuotCompar = value; }
        }
        protected SWOT_MFG.FrmSubconOprMap FrmSubconOprMap;
        public SWOT_MFG.FrmSubconOprMap FrmSubconOprMapSp
        {
            get { return FrmSubconOprMap; }
            set { FrmSubconOprMap = value; }
        }


        protected SWOT_MFG.FrmServiceMaster FrmServiceMaster;
        public SWOT_MFG.FrmServiceMaster FrmServiceMasterSp
        {
            get { return FrmServiceMaster; }
            set { FrmServiceMaster = value; }
        }
        protected SWOT_MFG.FrmServicePo FrmServicePo;
        public SWOT_MFG.FrmServicePo FrmServicePosp
        {
            get { return FrmServicePo; }
            set { FrmServicePo = value; }
        }
        protected SWOT_MFG.FrmMFGLocation FrmMFGLocation;
        public SWOT_MFG.FrmMFGLocation FrmMFGLocationSp
        {
            get { return FrmMFGLocation; }
            set { FrmMFGLocation = value; }
        }
        protected SWOT_MFG.FrmBom FrmBom;
        public SWOT_MFG.FrmBom FrmBomSp
        {
            get { return FrmBom; }
            set { FrmBom = value; }
        }
        protected SWOT_MFG.FrmBom1 FrmBom1;
        public SWOT_MFG.FrmBom1 FrmBom1Sp
        {
            get { return FrmBom1; }
            set { FrmBom1 = value; }
        }
        protected SWOT_MFG.FrmClass FrmClass;
        public SWOT_MFG.FrmClass FrmClasssp
        {
            get { return FrmClass; }
            set { FrmClass = value; }
        }
        protected SWOT_MFG.FrmMainGroupMaster FrmMainGroupMaster;
        public SWOT_MFG.FrmMainGroupMaster FrmMainGroupMasterSp
        {
            get { return FrmMainGroupMaster; }
            set { FrmMainGroupMaster = value; }
        }
        protected SWOT_MFG.FrmStockopening FrmStockopening;
        public SWOT_MFG.FrmStockopening FrmStockopeningSp
        {
            get { return FrmStockopening; }
            set { FrmStockopening = value; }
        }

        protected SWOT_MFG.FrmSubGroupMaster FrmSubGroupMaster;
        public SWOT_MFG.FrmSubGroupMaster FrmSubGroupMasterSp
        {
            get { return FrmSubGroupMaster; }
            set { FrmSubGroupMaster = value; }
        }

        protected SWOT_MFG.FrmItemDetails FrmItemDetails;
        public SWOT_MFG.FrmItemDetails FrmItemDetailssp
        {
            get { return FrmItemDetails; }
            set { FrmItemDetails = value; }
        }
        //protected SWOT_MFG.FrmGroupMaster FrmGroupMaster;
        //public SWOT_MFG.FrmGroupMaster FrmGroupMasterSp
        //{
        //    get { return FrmGroupMaster; }
        //    set { FrmGroupMaster = value; }
        //}

        protected SWOT_MFG.FrmCategoryMaster FrmCategoryMaster;
        public SWOT_MFG.FrmCategoryMaster FrmCategoryMasterSp
        {
            get { return FrmCategoryMaster; }
            set { FrmCategoryMaster = value; }
        }

        protected SWOT_MFG.FrmVendorItemMap FrmVendorItemMap;
        public SWOT_MFG.FrmVendorItemMap FrmVendorItemMapsp
        {
            get { return FrmVendorItemMap; }
            set { FrmVendorItemMap = value; }
        }


        protected SWOT_MFG.FrmItemConversionMap FrmItemConversionMap;
        public SWOT_MFG.FrmItemConversionMap FrmItemConversionMapSp
        {
            get { return FrmItemConversionMap; }
            set { FrmItemConversionMap = value; }
        }


        /***** TRANSACTION ********/
        protected SWOT_MFG.FrmPOSupplier FrmPOSupplier;
        public SWOT_MFG.FrmPOSupplier FrmPOSuppliersp
        {
            get { return FrmPOSupplier; }
            set { FrmPOSupplier = value; }
        }

        protected SWOT_MFG.FrmSCPO FrmSCPO;
        public SWOT_MFG.FrmSCPO FrmSCPOSp
        {
            get { return FrmSCPO; }
            set { FrmSCPO = value; }
        }

        protected SWOT_MFG.FrmPurIndent FrmPurIndent;
        public SWOT_MFG.FrmPurIndent FrmPurIndentsp
        {
            get { return FrmPurIndent; }
            set { FrmPurIndent = value; }
        }
        protected SWOT_MFG.FrmSupEnq FrmSupEnq;
        public SWOT_MFG.FrmSupEnq FrmSupEnqsp
        {
            get { return FrmSupEnq; }
            set { FrmSupEnq = value; }
        }
        protected SWOT_MFG.FrmSupQuot FrmSupQuot;
        public SWOT_MFG.FrmSupQuot FrmSupQuotsp
        {
            get { return FrmSupQuot; }
            set { FrmSupQuot = value; }
        }


        protected SWOT_MFG.FrmSuppPOAmd FrmSuppPOAmd;
        public SWOT_MFG.FrmSuppPOAmd FrmSuppPOAmdsp
        {
            get { return FrmSuppPOAmd; }
            set { FrmSuppPOAmd = value; }
        }

        protected SWOT_MFG.FrmSupSch FrmSupSch;
        public SWOT_MFG.FrmSupSch FrmSupSchSp
        {
            get { return FrmSupSch; }
            set { FrmSupSch = value; }
        }

        protected SWOT_MFG.FrmSupSchPOAmd FrmSupSchPOAmd;
        public SWOT_MFG.FrmSupSchPOAmd FrmSupSchPOAmdSp
        {
            get { return FrmSupSchPOAmd; }
            set { FrmSupSchPOAmd = value; }
        }

        protected SWOT_MFG.FrmSubConPoSch FrmSubConPoSch;
        public SWOT_MFG.FrmSubConPoSch FrmSubConPoSchSp
        {
            get { return FrmSubConPoSch; }
            set { FrmSubConPoSch = value; }
        }

        #endregion

        #region Reports(Purchase)
        ///Report screen////

        protected SWOT_MFG.FrmPoSummaryRpt FrmPoSummaryRpt;
        public SWOT_MFG.FrmPoSummaryRpt FrmPoSummaryRptSp
        {
            get { return FrmPoSummaryRpt; }
            set { FrmPoSummaryRpt = value; }
        }
        protected SWOT_MFG.FrmMRP FrmMRP;
        public SWOT_MFG.FrmMRP FrmMRPSp
        {
            get { return FrmMRP; }
            set { FrmMRP = value; }
        }
        #endregion

        #region Accounts

        /***** MASTER ********/

        protected SWOT_MFG.FrmBRSReport FrmBRSReport;
        public SWOT_MFG.FrmBRSReport FrmBRSReportSp
        {
            get { return FrmBRSReport; }
            set { FrmBRSReport = value; }
        }


        protected SWOT_MFG.FrmDebitNotePend FrmDebitNotePend;
        public SWOT_MFG.FrmDebitNotePend FrmDebitNotePendSp
        {
            get { return FrmDebitNotePend; }
            set { FrmDebitNotePend = value; }

        }


        protected SWOT_MFG.FrmAccountMaster FrmAccountMaster;
        public SWOT_MFG.FrmAccountMaster FrmAccountMasterSp
        {
            get { return FrmAccountMaster; }
            set { FrmAccountMaster = value; }

        }
        protected SWOT_MFG.FrmTaxMaster FrmTaxMaster;
        public SWOT_MFG.FrmTaxMaster FrmTaxMasterSp
        {
            get { return FrmTaxMaster; }
            set { FrmTaxMaster = value; }
        }
        protected SWOT_MFG.FrmTaxGroup FrmTaxGroup;
        public SWOT_MFG.FrmTaxGroup FrmTaxGroupsp
        {
            get { return FrmTaxGroup; }
            set { FrmTaxGroup = value; }
        }
        protected SWOT_MFG.FrmClosingStock FrmClosingStock;
        public SWOT_MFG.FrmClosingStock FrmClosingStockSp
        {
            get { return FrmClosingStock; }
            set { FrmClosingStock = value; }

        }
        protected SWOT_MFG.FrmExpenseJournal FrmExpenseJournal;
        public SWOT_MFG.FrmExpenseJournal FrmExpenseJournalSp
        {
            get { return FrmExpenseJournal; }
            set { FrmExpenseJournal = value; }
        }

        protected SWOT_MFG.FrmLocation FrmLocation;
        public SWOT_MFG.FrmLocation FrmLocationSp
        {
            get { return FrmLocation; }
            set { FrmLocation = value; }
        }
        protected SWOT_MFG.FrmTDSCategory FrmTDSCategory;
        public SWOT_MFG.FrmTDSCategory FrmTDSCategorysp
        {
            get { return FrmTDSCategory; }
            set { FrmTDSCategory = value; }
        }
        protected SWOT_MFG.FrmTDS FrmTDS;
        public SWOT_MFG.FrmTDS FrmTDSsp
        {
            get { return FrmTDS; }
            set { FrmTDS = value; }
        }
        protected SWOT_MFG.FrmServiceTaxAbatement FrmServiceTaxAbatement;
        public SWOT_MFG.FrmServiceTaxAbatement FrmServiceTaxAbatementsp
        {
            get { return FrmServiceTaxAbatement; }
            set { FrmServiceTaxAbatement = value; }
        }
        protected SWOT_MFG.FrmMobileDetails FrmScheduleDetails;
        public SWOT_MFG.FrmMobileDetails FrmScheduleDetailsSp
        {
            get { return FrmScheduleDetails; }
            set { FrmScheduleDetails = value; }
        }

        protected SWOT_MFG.FrmCostCategory FrmCostCategory;
        public SWOT_MFG.FrmCostCategory FrmCostCategorySp
        {
            get { return FrmCostCategory; }
            set { FrmCostCategory = value; }
        }

        protected SWOT_MFG.FrmCostCenter FrmCostCenter;
        public SWOT_MFG.FrmCostCenter FrmCostCenterSp
        {
            get { return FrmCostCenter; }
            set { FrmCostCenter = value; }
        }
        protected SWOT_MFG.FrmFinalSettlement FrmFinalSettlement;
        public SWOT_MFG.FrmFinalSettlement FrmFinalSettlementsp
        {
            get { return FrmFinalSettlement; }
            set { FrmFinalSettlement = value; }
        }
        protected SWOT_MFG.FrmSupplierPaymentAdvise FrmSupplierPaymentAdvise;
        public SWOT_MFG.FrmSupplierPaymentAdvise FrmSupplierPaymentAdvisesp
        {
            get { return FrmSupplierPaymentAdvise; }
            set { FrmSupplierPaymentAdvise = value; }
        }
        protected SWOT_MFG.FrmDepreciationMap FrmDepreciationMap;
        public SWOT_MFG.FrmDepreciationMap FrmDepreciationMapsp
        {
            get { return FrmDepreciationMap; }
            set { FrmDepreciationMap = value; }
        }
        protected SWOT_MFG.AccountCategory AccountCategory;
        public SWOT_MFG.AccountCategory AccountCategorySp
        {
            get { return AccountCategory; }
            set { AccountCategory = value; }
        }
        protected SWOT_MFG.GroupHeader GroupHeader;
        public SWOT_MFG.GroupHeader GroupHeaderSp
        {
            get { return GroupHeader; }
            set { GroupHeader = value; }
        }

        protected SWOT_MFG.FrmDiscountMaster FrmDiscountMaster;
        public SWOT_MFG.FrmDiscountMaster FrmDiscountMasterSp
        {
            get { return FrmDiscountMaster; }
            set { FrmDiscountMaster = value; }
        }

        protected SWOT_MFG.FrmSubGroup FrmSubGroup;
        public SWOT_MFG.FrmSubGroup FrmSubGroupSp
        {
            get { return FrmSubGroup; }
            set { FrmSubGroup = value; }
        }
        protected SWOT_MFG.FrmCashBank FrmCashBank;
        public SWOT_MFG.FrmCashBank FrmCashBankSp
        {
            get { return FrmCashBank; }
            set { FrmCashBank = value; }
        }
        protected SWOT_MFG.FrmChangeSubGroup FrmChangeSubGroup;
        public SWOT_MFG.FrmChangeSubGroup FrmChangeSubGroupSp
        {
            get { return FrmChangeSubGroup; }
            set { FrmChangeSubGroup = value; }
        }
        protected SWOT_MFG.FrmBankAccount FrmBankAccount;
        public SWOT_MFG.FrmBankAccount FrmBankAccountsp
        {
            get { return FrmBankAccount; }
            set { FrmBankAccount = value; }
        }
        protected SWOT_MFG.FrmState FrmState;
        public SWOT_MFG.FrmState FrmStatesp
        {
            get { return FrmState; }
            set { FrmState = value; }
        }
        protected SWOT_MFG.FrmBRSOpen FrmBRSOpen;
        public SWOT_MFG.FrmBRSOpen FrmBRSOpensp
        {
            get { return FrmBRSOpen; }
            set { FrmBRSOpen = value; }
        }

        protected SWOT_MFG.FrmSubCategory FrmSubCategory;
        public SWOT_MFG.FrmSubCategory FrmSubCategorysp
        {
            get { return FrmSubCategory; }
            set { FrmSubCategory = value; }
        }
        /***** TRANSACTION ********/


        protected SWOT_MFG.FrmLedger FrmLedger;
        public SWOT_MFG.FrmLedger FrmLedgerSp
        {
            get { return FrmLedger; }
            set { FrmLedger = value; }
        }

        protected SWOT_MFG.FrmCustomerReceivable FrmCustomerReceivable;
        public SWOT_MFG.FrmCustomerReceivable FrmCustomerReceivableSp
        {
            get { return FrmCustomerReceivable; }
            set { FrmCustomerReceivable = value; }
        }
        protected SWOT_MFG.FrmSupplierPayable FrmSupplierPayable;
        public SWOT_MFG.FrmSupplierPayable FrmSupplierPayableSp
        {
            get { return FrmSupplierPayable; }
            set { FrmSupplierPayable = value; }
        }
        protected SWOT_MFG.FrmDayBook FrmDayBook;
        public SWOT_MFG.FrmDayBook FrmDayBookSp
        {
            get { return FrmDayBook; }
            set { FrmDayBook = value; }
        }
        protected SWOT_MFG.FrmSystemJV FrmSystemJV;
        public SWOT_MFG.FrmSystemJV FrmSystemJVSp
        {
            get { return FrmSystemJV; }
            set { FrmSystemJV = value; }
        }


        protected SWOT_MFG.FrmImportPurchaseBill FrmImportPurchaseBill;
        public SWOT_MFG.FrmImportPurchaseBill FrmImportPurchaseBillCls
        {
            get { return FrmImportPurchaseBill; }
            set { FrmImportPurchaseBill = value; }
        }


        protected SWOT_MFG.FrmEmployeeITDetails FrmEmployeeITDetails;
        public SWOT_MFG.FrmEmployeeITDetails FrmEmployeeITDetailssp
        {
            get { return FrmEmployeeITDetails; }
            set { FrmEmployeeITDetails = value; }
        }


        protected SWOT_MFG.FrmCustomerReceipt FrmCustomerReceipt;
        public SWOT_MFG.FrmCustomerReceipt FrmCustomerReceiptSp
        {
            get { return FrmCustomerReceipt; }
            set { FrmCustomerReceipt = value; }
        }
        protected SWOT_MFG.FrmBankReceipt FrmBankReceipt;
        public SWOT_MFG.FrmBankReceipt FrmBankReceiptSp
        {
            get { return FrmBankReceipt; }
            set { FrmBankReceipt = value; }
        }
        protected SWOT_MFG.FrmCashReceipts FrmCashReceipts;
        public SWOT_MFG.FrmCashReceipts FrmCashReceiptssp
        {
            get { return FrmCashReceipts; }
            set { FrmCashReceipts = value; }
        }
        protected SWOT_MFG.FrmPurchesBillEntry FrmPurchesBillEntry;
        public SWOT_MFG.FrmPurchesBillEntry FrmPurchesBillEntrysp
        {
            get { return FrmPurchesBillEntry; }
            set { FrmPurchesBillEntry = value; }
        }


        protected SWOT_MFG.FrmPurchesBillEntryCap FrmPurchesBillEntryCap;
        public SWOT_MFG.FrmPurchesBillEntryCap FrmPurchesBillEntryCapsp
        {
            get { return FrmPurchesBillEntryCap; }
            set { FrmPurchesBillEntryCap = value; }
        }

        protected SWOT_MFG.FrmCashPayments FrmCashPayments;
        public SWOT_MFG.FrmCashPayments FrmCashPaymentssp
        {
            get { return FrmCashPayments; }
            set { FrmCashPayments = value; }
        }
        //protected SWOT_MFG.FrmCashPaymentsLoan FrmCashPaymentsLoan;
        //public SWOT_MFG.FrmCashPaymentsLoan FrmCashPaymentsLoansp
        //{
        //    get { return FrmCashPaymentsLoan; }
        //    set { FrmCashPaymentsLoan = value; }
        //}
        protected SWOT_MFG.FrmCreditNote FrmCreditNote;
        public SWOT_MFG.FrmCreditNote FrmCreditNotesp
        {
            get { return FrmCreditNote; }
            set { FrmCreditNote = value; }
        }
        protected SWOT_MFG.FrmDebitNote FrmDebitNote;
        public SWOT_MFG.FrmDebitNote FrmDebitNotesp
        {
            get { return FrmDebitNote; }
            set { FrmDebitNote = value; }
        }
        protected SWOT_MFG.FrmSupplierPayment FrmSupplierPayment;
        public SWOT_MFG.FrmSupplierPayment FrmSupplierPaymentsp
        {
            get { return FrmSupplierPayment; }
            set { FrmSupplierPayment = value; }
        }
        protected SWOT_MFG.FrmJournal FrmJournal;
        public SWOT_MFG.FrmJournal FrmJournalsp
        {
            get { return FrmJournal; }
            set { FrmJournal = value; }
        }


        protected SWOT_MFG.FrmGenJournal FrmGenJournal;
        public SWOT_MFG.FrmGenJournal FrmGenJournalSp
        {
            get { return FrmGenJournal; }
            set { FrmGenJournal = value; }
        }


        protected SWOT_MFG.FrmContraEntry FrmContraEntry;
        public SWOT_MFG.FrmContraEntry FrmContraEntrysp
        {
            get { return FrmContraEntry; }
            set { FrmContraEntry = value; }
        }
        protected SWOT_MFG.FrmAccountLedger frmaccountLedger;
        public SWOT_MFG.FrmAccountLedger FrmAccountLedgersp
        {
            get { return frmaccountLedger; }
            set { frmaccountLedger = value; }
        }
        protected SWOT_MFG.FrmBankPayments FrmBankPayments;
        public SWOT_MFG.FrmBankPayments FrmBankPaymentssp
        {
            get { return FrmBankPayments; }
            set { FrmBankPayments = value; }
        }
        //protected SWOT_MFG.FrmBankPaymentsLoan FrmBankPaymentsLoan;
        //public SWOT_MFG.FrmBankPaymentsLoan FrmBankPaymentsLoansp
        //{
        //    get { return FrmBankPaymentsLoan; }
        //    set { FrmBankPaymentsLoan = value; }
        //}
        protected SWOT_MFG.FrmReconciliation FrmReconciliation;
        public SWOT_MFG.FrmReconciliation FrmReconciliationSp
        {
            get { return FrmReconciliation; }
            set { FrmReconciliation = value; }
        }
        protected SWOT_MFG.FrmMISExpenses FrmMISExpenses;
        public SWOT_MFG.FrmMISExpenses FrmMISExpensesSp
        {
            get { return FrmMISExpenses; }
            set { FrmMISExpenses = value; }
        }
        protected SWOT_MFG.FrmMISBRS FrmMISBRS;
        public SWOT_MFG.FrmMISBRS FrmMISBRSsp
        {
            get { return FrmMISBRS; }
            set { FrmMISBRS = value; }
        }
        protected SWOT_MFG.FrmTdsPaymentVoucher FrmTdsPaymentVoucher;
        public SWOT_MFG.FrmTdsPaymentVoucher FrmTdsPaymentVouchersp
        {
            get { return FrmTdsPaymentVoucher; }
            set { FrmTdsPaymentVoucher = value; }
        }
        protected SWOT_MFG.FrmCheckBookDetails FrmCheckBookDetails;
        public SWOT_MFG.FrmCheckBookDetails FrmCheckBookDetailssp
        {
            get { return FrmCheckBookDetails; }
            set { FrmCheckBookDetails = value; }
        }
        protected SWOT_MFG.FrmBankintcalc FrmBankintcalc;
        public SWOT_MFG.FrmBankintcalc FrmBankintcalcsp
        {
            get { return FrmBankintcalc; }
            set { FrmBankintcalc = value; }
        }
        protected SWOT_MFG.FrmVatArrival FrmVatArrival;
        public SWOT_MFG.FrmVatArrival FrmVatArrivalsp
        {
            get { return FrmVatArrival; }
            set { FrmVatArrival = value; }
        }
        protected SWOT_MFG.FrmEmployeeIncomeTax FrmEmployeeIncomeTax;
        public SWOT_MFG.FrmEmployeeIncomeTax FrmEmployeeIncomeTaxsp
        {
            get { return FrmEmployeeIncomeTax; }
            set { FrmEmployeeIncomeTax = value; }
        }
        #endregion

        #region Store


        protected SWOT_MFG.FrmStockJournal FrmStockJournal;
        public SWOT_MFG.FrmStockJournal FrmStockJournalSp
        {
            get { return FrmStockJournal; }
            set { FrmStockJournal = value; }
        }


        protected SWOT_MFG.FrmItemStkReConcilation FrmItemStkReConcilation;
        public SWOT_MFG.FrmItemStkReConcilation FrmItemStkReConcilationSp
        {
            get { return FrmItemStkReConcilation; }
            set { FrmItemStkReConcilation = value; }
        }

        protected SWOT_MFG.FrmIssueStkRecon FrmIssueStkRecon;
        public SWOT_MFG.FrmIssueStkRecon FrmIssueStkReconSp
        {
            get { return FrmIssueStkRecon; }
            set { FrmIssueStkRecon = value; }
        }
        protected SWOT_MFG.FrmPartStkReConcilation FrmPartStkReConcilation;
        public SWOT_MFG.FrmPartStkReConcilation FrmPartStkReConcilationSp
        {
            get { return FrmPartStkReConcilation; }
            set { FrmPartStkReConcilation = value; }
        }
        protected SWOT_MFG.FrmSCOpenStock FrmSCOpenStock;
        public SWOT_MFG.FrmSCOpenStock FrmSCOpenStockSp
        {
            get { return FrmSCOpenStock; }
            set { FrmSCOpenStock = value; }
        }
        protected SWOT_MFG.frmScRecon frmScRecon;
        public SWOT_MFG.frmScRecon frmScReconSp
        {
            get { return frmScRecon; }
            set { frmScRecon = value; }
        }
        protected SWOT_MFG.FrmFinalStockRecon FrmFinalStockRecon;
        public SWOT_MFG.FrmFinalStockRecon FrmFinalStockReconSp
        {
            get { return FrmFinalStockRecon; }
            set { FrmFinalStockRecon = value; }
        }

        protected SWOT_MFG.FrmSCGRNSummaryRpt FrmSCGRNSummaryRpt;
        public SWOT_MFG.FrmSCGRNSummaryRpt FrmSCGRNSummaryRptSp
        {
            get { return FrmSCGRNSummaryRpt; }
            set { FrmSCGRNSummaryRpt = value; }
        }

        protected SWOT_MFG.FrmOpenJob FrmOpenJob;
        public SWOT_MFG.FrmOpenJob FrmOpenJobSp
        {
            get { return FrmOpenJob; }
            set { FrmOpenJob = value; }
        }
        protected SWOT_MFG.FrmCustGrn FrmCustGrn;
        public SWOT_MFG.FrmCustGrn FrmCustGrnSp
        {
            get { return FrmCustGrn; }
            set { FrmCustGrn = value; }
        }
        protected SWOT_MFG.FrmSupGrn FrmSupGrn;
        public SWOT_MFG.FrmSupGrn FrmSupGrnSp
        {
            get { return FrmSupGrn; }
            set { FrmSupGrn = value; }
        }
        protected SWOT_MFG.FrmOverAllStockDetails FrmOverAllStockDetails;
        public SWOT_MFG.FrmOverAllStockDetails FrmOverAllStockDetailsSp
        {
            get { return FrmOverAllStockDetails; }
            set { FrmOverAllStockDetails = value; }
        }
        protected SWOT_MFG.frmRetDc frmRetDc;
        public SWOT_MFG.frmRetDc frmRetDcSp
        {
            get { return frmRetDc; }
            set { frmRetDc = value; }
        }


        protected SWOT_MFG.FrmSCGrn FrmSCGrn;
        public SWOT_MFG.FrmSCGrn FrmSCGrnSp
        {
            get { return FrmSCGrn; }
            set { FrmSCGrn = value; }
        }
        protected SWOT_MFG.FrmSCGrnWithoutJobcard FrmSCGrnWithoutJobcard;
        public SWOT_MFG.FrmSCGrnWithoutJobcard FrmSCGrnWithoutJobcardSp
        {
            get { return FrmSCGrnWithoutJobcard; }
            set { FrmSCGrnWithoutJobcard = value; }
        }



        protected SWOT_MFG.FrmSubDc FrmSubDc;
        public SWOT_MFG.FrmSubDc FrmSubDcSp
        {
            get { return FrmSubDc; }
            set { FrmSubDc = value; }
        }
        protected SWOT_MFG.FrmSubDcWithoutJobcard FrmSubDcWithoutJobcard;
        public SWOT_MFG.FrmSubDcWithoutJobcard FrmSubDcWithoutJobcardSp
        {
            get { return FrmSubDcWithoutJobcard; }
            set { FrmSubDcWithoutJobcard = value; }
        }
        protected SWOT_MFG.frmRetGrn frmRetGrn;
        public SWOT_MFG.frmRetGrn frmRetGrnSp
        {
            get { return frmRetGrn; }
            set { frmRetGrn = value; }
        }


        protected SWOT_MFG.FrmJobCard FrmJobCard;
        public SWOT_MFG.FrmJobCard FrmJobCardSp
        {
            get { return FrmJobCard; }
            set { FrmJobCard = value; }
        }

        protected SWOT_MFG.FrmJobOrder FrmJobOrder;
        public SWOT_MFG.FrmJobOrder FrmJobOrderSp
        {
            get { return FrmJobOrder; }
            set { FrmJobOrder = value; }
        }


        protected SWOT_MFG.FrmGateInward FrmGateInward;
        public SWOT_MFG.FrmGateInward FrmGateInwardSp
        {
            get { return FrmGateInward; }
            set { FrmGateInward = value; }
        }

        protected SWOT_MFG.FrmMatIssue FrmMatIssue;
        public SWOT_MFG.FrmMatIssue FrmMatIssueSp
        {
            get { return FrmMatIssue; }
            set { FrmMatIssue = value; }
        }
        protected SWOT_MFG.FrmMatReq FrmMatReq;
        public SWOT_MFG.FrmMatReq FrmMatReqSp
        {
            get { return FrmMatReq; }
            set { FrmMatReq = value; }
        }
        protected SWOT_MFG.FrmDisAssembleRequest FrmDisAssembleRequest;
        public SWOT_MFG.FrmDisAssembleRequest FrmDisAssembleRequestSp
        {
            get { return FrmDisAssembleRequest; }
            set { FrmDisAssembleRequest = value; }
        }

        protected SWOT_MFG.FrmGenMatIss FrmGenMatIss;
        public SWOT_MFG.FrmGenMatIss FrmGenMatIssSp
        {
            get { return FrmGenMatIss; }
            set { FrmGenMatIss = value; }
        }

        protected SWOT_MFG.FrmDisAssembleIssue FrmDisAssemblyIssue;
        public SWOT_MFG.FrmDisAssembleIssue FrmDisAssemblyIssueSp
        {
            get { return FrmDisAssemblyIssue; }
            set { FrmDisAssemblyIssue = value; }
        }


        protected SWOT_MFG.FrmInwardNote FrmInwardNote;
        public SWOT_MFG.FrmInwardNote FrmInwardNoteSp
        {
            get { return FrmInwardNote; }
            set { FrmInwardNote = value; }
        }

        protected SWOT_MFG.FrmMatReturn FrmMatReturn;
        public SWOT_MFG.FrmMatReturn FrmMatReturnSP
        {
            get { return FrmMatReturn; }
            set { FrmMatReturn = value; }
        }


        protected SWOT_MFG.FrmStoreInward FrmStoreInward;
        public SWOT_MFG.FrmStoreInward FrmStoreInwardSp
        {
            get { return FrmStoreInward; }
            set { FrmStoreInward = value; }
        }
        protected SWOT_MFG.FrmTariff FrmTariff;
        public SWOT_MFG.FrmTariff FrmTariffSp
        {
            get { return FrmTariff; }
            set { FrmTariff = value; }
        }
        protected SWOT_MFG.FrmStockStatement FrmStockStatement;
        public SWOT_MFG.FrmStockStatement FrmStockStatementSp
        {
            get { return FrmStockStatement; }
            set { FrmStockStatement = value; }
        }

        #endregion

        #region Reports(Stores Module)
        protected SWOT_MFG.FrmGrnPendingDetails FrmGrnPendingDetails;
        public SWOT_MFG.FrmGrnPendingDetails FrmGrnPendingDetailsSp
        {
            get { return FrmGrnPendingDetails; }
            set { FrmGrnPendingDetails = value; }
        }


        protected SWOT_MFG.FrmSCLedger FrmSCLedger;
        public SWOT_MFG.FrmSCLedger FrmSCLedgerCls
        {
            get { return FrmSCLedger; }
            set { FrmSCLedger = value; }
        }



        protected SWOT_MFG.FrmItemIssueStkDet FrmItemIssueStkDet;
        public SWOT_MFG.FrmItemIssueStkDet FrmItemIssueStkDetSp
        {
            get { return FrmItemIssueStkDet; }
            set { FrmItemIssueStkDet = value; }
        }

        protected SWOT_MFG.FrmFgLedger FrmFgLedger;
        public SWOT_MFG.FrmFgLedger FrmFgLedgerSp
        {
            get { return FrmFgLedger; }
            set { FrmFgLedger = value; }
        }



        protected SWOT_MFG.FrmStockLedgerDetails FrmStockLedgerDetails;
        public SWOT_MFG.FrmStockLedgerDetails FrmStockLedgerDetailsSp
        {
            get { return FrmStockLedgerDetails; }
            set { FrmStockLedgerDetails = value; }
        }


        protected SWOT_MFG.FrmSCDCSummaryRpt FrmSCDCSummaryRpt;
        public SWOT_MFG.FrmSCDCSummaryRpt FrmSCDCSummaryRptSp
        {
            get { return FrmSCDCSummaryRpt; }
            set { FrmSCDCSummaryRpt = value; }
        }


        public SWOT_MFG.FrmItemStockTrns FrmItemStockTrnsSp;
        public SWOT_MFG.FrmItemStockTrns FrmItemStockTrns
        {
            get { return FrmItemStockTrnsSp; }
            set { FrmItemStockTrnsSp = value; }
        }

        protected SWOT_MFG.FrmStockDetails FrmStockDetails;
        public SWOT_MFG.FrmStockDetails FrmStockDetailsSp
        {
            get { return FrmStockDetails; }
            set { FrmStockDetails = value; }
        }

        protected SWOT_MFG.SubContractorGrnPend SubContractorGrnPend;
        public SWOT_MFG.SubContractorGrnPend SubContractorGrnPendSp
        {
            get { return SubContractorGrnPend; }
            set { SubContractorGrnPend = value; }
        }
        protected SWOT_MFG.FrmGRNSummary FrmGRNSummary;
        public SWOT_MFG.FrmGRNSummary FrmGRNSummarySp
        {
            get { return FrmGRNSummary; }
            set { FrmGRNSummary = value; }
        }


        protected SWOT_MFG.FrmPoVsGRNPendDetails FrmPoVsGRNPendDetails;
        public SWOT_MFG.FrmPoVsGRNPendDetails FrmPoVsGRNPendDetailsSp
        {
            get { return FrmPoVsGRNPendDetails; }
            set { FrmPoVsGRNPendDetails = value; }
        }
        protected SWOT_MFG.JobcardTraceability JobcardTraceability;
        public SWOT_MFG.JobcardTraceability JobcardTraceabilitySp
        {
            get { return JobcardTraceability; }
            set { JobcardTraceability = value; }
        }
        protected SWOT_MFG.FrmSCDCPendingReport FrmSCDCPendingReport;
        public SWOT_MFG.FrmSCDCPendingReport FrmSCDCPendingReportSp
        {
            get { return FrmSCDCPendingReport; }
            set { FrmSCDCPendingReport = value; }
        }


        #endregion

        #region Sales

        /***** MASTER ********/



        //protected SWOT_MFG.CustomerChequeDetails CustomerChequeDetails;
        //public SWOT_MFG.CustomerChequeDetails CustomerChequeDetailsSp
        //{
        //    get { return CustomerChequeDetails; }
        //    set { CustomerChequeDetails = value; }
        //}


        protected SWOT_MFG.SalesRegister SalesRegister;
        public SWOT_MFG.SalesRegister SalesRegisterSp
        {
            get { return SalesRegister; }
            set { SalesRegister = value; }

        }

        //protected SWOT_MFG.FrmServiceCallRegister FrmServiceCallRegister;
        //public SWOT_MFG.FrmServiceCallRegister FrmServiceCallRegisterSp
        //{
        //    get { return FrmServiceCallRegister; }
        //    set { FrmServiceCallRegister = value; }
        //}


        protected SWOT_MFG.FrmCustomer FrmCustomer;
        public SWOT_MFG.FrmCustomer FrmCustomersp
        {
            get { return FrmCustomer; }
            set { FrmCustomer = value; }
        }

        protected SWOT_MFG.FrmBankAccountSales FrmBankAccountSales;
        public SWOT_MFG.FrmBankAccountSales FrmBankAccountSalesSp
        {
            get { return FrmBankAccountSales; }
            set { FrmBankAccountSales = value; }
        }

        protected SWOT_MFG.FrmSchemeConsumer FrmSchemeConsumer;
        public SWOT_MFG.FrmSchemeConsumer FrmSchemeConsumersp
        {
            get { return FrmSchemeConsumer; }
            set { FrmSchemeConsumer = value; }
        }

        protected SWOT_MFG.frmMCSprint frmMCSprint;
        public SWOT_MFG.frmMCSprint frmMCSprintSp
        {
            get { return frmMCSprint; }
            set { frmMCSprint = value; }
        }

        protected SWOT_MFG.FrmCurrency FrmCurrency;
        public SWOT_MFG.FrmCurrency FrmCurrencysp
        {
            get { return FrmCurrency; }
            set { FrmCurrency = value; }
        }
        protected SWOT_MFG.FrmUOM FrmUOM;
        public SWOT_MFG.FrmUOM FrmUOMsp
        {
            get { return FrmUOM; }
            set { FrmUOM = value; }
        }


        protected SWOT_MFG.FrmDistributor FrmDistributor;
        public SWOT_MFG.FrmDistributor FrmDistributorsp
        {
            get { return FrmDistributor; }
            set { FrmDistributor = value; }
        }

        protected SWOT_MFG.FrmLoanApproval FrmLoanApproval;
        public SWOT_MFG.FrmLoanApproval FrmLoanApprovalsp
        {
            get { return FrmLoanApproval; }
            set { FrmLoanApproval = value; }
        }


        protected SWOT_MFG.FrmJcCalendar FrmJcCalendar;
        public SWOT_MFG.FrmJcCalendar FrmJcCalendarsp
        {
            get { return FrmJcCalendar; }
            set { FrmJcCalendar = value; }
        }


        protected SWOT_MFG.FrmProductDetails FrmProductDetails;
        public SWOT_MFG.FrmProductDetails FrmProductDetailssp
        {
            get { return FrmProductDetails; }
            set { FrmProductDetails = value; }
        }
        protected SWOT_MFG.FrmAreaMaster FrmAreaMaster;
        public SWOT_MFG.FrmAreaMaster FrmAreaMastersp
        {
            get { return FrmAreaMaster; }
            set { FrmAreaMaster = value; }
        }

        protected SWOT_MFG.FrmFieldForce FrmFieldForce;
        public SWOT_MFG.FrmFieldForce FrmFieldForceSp
        {
            get { return FrmFieldForce; }
            set { FrmFieldForce = value; }
        }


        /***** TRANSACTION ********/

        protected SWOT_MFG.FrmSalesReturnInsp FrmSalesReturnInsp;
        public SWOT_MFG.FrmSalesReturnInsp FrmSalesReturnInspSp
        {
            get { return FrmSalesReturnInsp; }
            set { FrmSalesReturnInsp = value; }
        }


        //protected SWOT_MFG.FrmCustPo FrmCustPo;
        //public SWOT_MFG.FrmCustPo FrmCustPosp
        //{
        //    get { return FrmCustPo; }
        //    set { FrmCustPo = value; }
        //}

        //protected SWOT_MFG.frmInvoice frmInvoice;
        //public SWOT_MFG.frmInvoice frmInvoicesp
        //{
        //    get { return frmInvoice; }
        //    set { frmInvoice = value; }
        //}
        //protected SWOT_MFG.FrmPricePanel FrmPricePanel;
        //public SWOT_MFG.FrmPricePanel FrmPricePanelSp
        //{
        //    get { return FrmPricePanel; }
        //    set { FrmPricePanel = value; }
        //}

        //protected SWOT_MFG.FrmSalesReturn FrmSalesReturn;
        //public SWOT_MFG.FrmSalesReturn FrmSalesReturnSP
        //{
        //    get { return FrmSalesReturn; }
        //    set { FrmSalesReturn = value; }
        //}
        protected SWOT_MFG.FrmExportInvoice FrmExportInvoice;
        public SWOT_MFG.FrmExportInvoice FrmExportInvoicesp
        {
            get { return FrmExportInvoice; }
            set { FrmExportInvoice = value; }
        }
        protected SWOT_MFG.FrmARE1 FrmARE1;
        public SWOT_MFG.FrmARE1 FrmARE1sp
        {
            get { return FrmARE1; }
            set { FrmARE1 = value; }
        }
        protected SWOT_MFG.FrmCT3Entry FrmCT3Entry;
        public SWOT_MFG.FrmCT3Entry FrmCT3Entrysp
        {
            get { return FrmCT3Entry; }
            set { FrmCT3Entry = value; }
        }

        #endregion

        #region Reports(Sales)



        protected SWOT_MFG.FrmDispatchReport FrmDispatchReport;
        public SWOT_MFG.FrmDispatchReport FrmDispatchReportSp
        {
            get { return FrmDispatchReport; }
            set { FrmDispatchReport = value; }
        }

        protected SWOT_MFG.InvoiceReport InvoiceReport;
        public SWOT_MFG.InvoiceReport InvoiceReportsp
        {
            get { return InvoiceReport; }
            set { InvoiceReport = value; }
        }

        protected SWOT_MFG.FrmFGListRpt FrmFGListRpt;
        public SWOT_MFG.FrmFGListRpt FrmFGListRptSp
        {
            get { return FrmFGListRpt; }
            set { FrmFGListRpt = value; }
        }

        protected SWOT_MFG.FrmStickerConfig FrmStickerConfig;
        public SWOT_MFG.FrmStickerConfig FrmStickerConfigSp
        {
            get { return FrmStickerConfig; }
            set { FrmStickerConfig = value; }
        }

        protected SWOT_MFG.FrmPurchasBillPend FrmPurchasBillPend;
        public SWOT_MFG.FrmPurchasBillPend FrmPurchasBillPendSp
        {
            get { return FrmPurchasBillPend; }
            set { FrmPurchasBillPend = value; }
        }

        protected SWOT_MFG.EnquiryQuotPending EnquiryQuotPending;
        public SWOT_MFG.EnquiryQuotPending EnquiryQuotPndRptSp
        {
            get { return EnquiryQuotPending; }
            set { EnquiryQuotPending = value; }
        }
        protected SWOT_MFG.FrmSCDCVsGRNReport FrmSCDCVsGRNReport;
        public SWOT_MFG.FrmSCDCVsGRNReport FrmSCDCVsGRNReportSp
        {
            get { return FrmSCDCVsGRNReport; }
            set { FrmSCDCVsGRNReport = value; }
        }
        protected SWOT_MFG.CustomerVsMonth CustomerVsMonth;
        public SWOT_MFG.CustomerVsMonth CustomerVsMonthSp
        {
            get { return CustomerVsMonth; }
            set { CustomerVsMonth = value; }
        }
        protected SWOT_MFG.FrmJobCardWiseStockRpt FrmJobCardWiseStockRpt;
        public SWOT_MFG.FrmJobCardWiseStockRpt FrmJobCardWiseStockRptSp
        {
            get { return FrmJobCardWiseStockRpt; }
            set { FrmJobCardWiseStockRpt = value; }
        }
        protected SWOT_MFG.FrmSTInOutReport FrmSTInOutReport;
        public SWOT_MFG.FrmSTInOutReport FrmSTInOutReportSp
        {
            get { return FrmSTInOutReport; }
            set { FrmSTInOutReport = value; }
        }


        #endregion

        #region Production

        protected SWOT_MFG.FrmSlNoAllocation FrmSlNoAllocation;
        public SWOT_MFG.FrmSlNoAllocation FrmSlNoAllocationSp
        {
            get { return FrmSlNoAllocation; }
            set { FrmSlNoAllocation = value; }
        }

        protected SWOT_MFG.FrmShearingProdEntry FrmShearingProdEntry;
        public SWOT_MFG.FrmShearingProdEntry FrmShearingProdEntrySp
        {
            get { return FrmShearingProdEntry; }
            set { FrmShearingProdEntry = value; }
        }
        protected SWOT_MFG.FrmReturnToStore FrmReturnToStore;
        public SWOT_MFG.FrmReturnToStore FrmReturnToStoresp
        {
            get { return FrmReturnToStore; }
            set { FrmReturnToStore = value; }
        }
        protected SWOT_MFG.FrmMould FrmMould;
        public SWOT_MFG.FrmMould FrmMouldsp
        {
            get { return FrmMould; }
            set { FrmMould = value; }
        }

        protected SWOT_MFG.FrmPrdEnt _FrmPrdEnt;
        public SWOT_MFG.FrmPrdEnt FrmPrdEntsp
        {
            get { return _FrmPrdEnt; }
            set { _FrmPrdEnt = value; }
        }
        protected SWOT_MFG.FrmRwPrdEnt FrmRwPrdEnt;
        public SWOT_MFG.FrmRwPrdEnt FrmRwPrdEntsp
        {
            get { return FrmRwPrdEnt; }
            set { FrmRwPrdEnt = value; }
        }
        protected SWOT_MFG.FrmShearingRequest FrmShearingRequest;
        public SWOT_MFG.FrmShearingRequest FrmShearingRequestsp
        {
            get { return FrmShearingRequest; }
            set { FrmShearingRequest = value; }
        }

        protected SWOT_MFG.FrmMacCategory FrmMacCategory;
        public SWOT_MFG.FrmMacCategory FrmMacCategorySp
        {
            get { return FrmMacCategory; }
            set { FrmMacCategory = value; }
        }

        protected SWOT_MFG.FrmMachine FrmMachine;
        public SWOT_MFG.FrmMachine FrmMachineSp
        {
            get { return FrmMachine; }
            set { FrmMachine = value; }
        }

        protected SWOT_MFG.frmFlowProcess frmFlowProcess;
        public SWOT_MFG.frmFlowProcess frmFlowProcesssp
        {
            get { return frmFlowProcess; }
            set { frmFlowProcess = value; }
        }


        protected SWOT_MFG.FrmJobInitiationNote FrmJobInitiationNote;
        public SWOT_MFG.FrmJobInitiationNote FrmJobInitiationNoteSP
        {
            get { return FrmJobInitiationNote; }
            set { FrmJobInitiationNote = value; }
        }

        protected SWOT_MFG.FrmGenMatReq FrmGenMatReq;
        public SWOT_MFG.FrmGenMatReq FrmGenMatReqSp
        {
            get { return FrmGenMatReq; }
            set { FrmGenMatReq = value; }
        }

        protected SWOT_MFG.FrmProdSchSum FrmProdSchSum;
        public SWOT_MFG.FrmProdSchSum FrmProdSchSumSp
        {
            get { return FrmProdSchSum; }
            set { FrmProdSchSum = value; }
        }

        #endregion

        #region Production (Reports)

        protected SWOT_MFG.frmBOMTreeReport frmBOMTreeReport;
        public SWOT_MFG.frmBOMTreeReport frmBOMTreeReportSp
        {
            get { return frmBOMTreeReport; }
            set { frmBOMTreeReport = value; }
        }

        protected SWOT_MFG.FrmMatReqVsIssue FrmMatReqVsIssue;
        public SWOT_MFG.FrmMatReqVsIssue FrmMatReqVsIssueSp
        {
            get { return FrmMatReqVsIssue; }
            set { FrmMatReqVsIssue = value; }
        }

        protected SWOT_MFG.FrmPructSummRpt FrmPructSummRpt;
        public SWOT_MFG.FrmPructSummRpt FrmPructSummRptSp
        {
            get { return FrmPructSummRpt; }
            set { FrmPructSummRpt = value; }
        }

        protected SWOT_MFG.FrmMatRetInsSum FrmMatRetInsSum;
        public SWOT_MFG.FrmMatRetInsSum FrmMatRetInsSumSp
        {
            get { return FrmMatRetInsSum; }
            set { FrmMatRetInsSum = value; }
        }
        #endregion

        #region Quality

        //Master//


        protected SWOT_MFG.frmReason frmReason;
        public SWOT_MFG.frmReason frmReasonsp
        {
            get { return frmReason; }
            set { frmReason = value; }
        }

        protected SWOT_MFG.FrmInstrument FrmInstrument;
        public SWOT_MFG.FrmInstrument FrmInstrumentsp
        {
            get { return FrmInstrument; }
            set { FrmInstrument = value; }
        }
        protected SWOT_MFG.FrmRecInspRpt FrmRecInspRpt;
        public SWOT_MFG.FrmRecInspRpt FrmRecInspRptsp
        {
            get { return FrmRecInspRpt; }
            set { FrmRecInspRpt = value; }
        }
        protected SWOT_MFG.FrmGauge FrmGauge;
        public SWOT_MFG.FrmGauge FrmGaugesp
        {
            get { return FrmGauge; }
            set { FrmGauge = value; }
        }

        protected SWOT_MFG.FrmFixture FrmFixture;
        public SWOT_MFG.FrmFixture FrmFixturesp
        {
            get { return FrmFixture; }
            set { FrmFixture = value; }
        }

        //Transaction//
        protected SWOT_MFG.FrmMatReturnInspection FrmMatReturnInspection;
        public SWOT_MFG.FrmMatReturnInspection FrmMatReturnInspectionShow
        {
            get { return FrmMatReturnInspection; }
            set { FrmMatReturnInspection = value; }
        }
        protected SWOT_MFG.FrmCaliEntry FrmCaliEntry;
        public SWOT_MFG.FrmCaliEntry FrmCaliEntrySp
        {
            get { return FrmCaliEntry; }
            set { FrmCaliEntry = value; }
        }

        protected SWOT_MFG.FrmInpInsp FrmInpInsp;
        public SWOT_MFG.FrmInpInsp FrmInpInspsp
        {
            get { return FrmInpInsp; }
            set { FrmInpInsp = value; }
        }


        protected SWOT_MFG.FrmCustInsp FrmCustInsp;
        public SWOT_MFG.FrmCustInsp FrmCustInspsp
        {
            get { return FrmCustInsp; }
            set { FrmCustInsp = value; }
        }
        protected SWOT_MFG.FrmRecInsp FrmRecInsp;
        public SWOT_MFG.FrmRecInsp FrmRecInspsp
        {
            get { return FrmRecInsp; }
            set { FrmRecInsp = value; }
        }
        protected SWOT_MFG.FrmItemSpec FrmItemSpec;
        public SWOT_MFG.FrmItemSpec FrmItemSpecsp
        {
            get { return FrmItemSpec; }
            set { FrmItemSpec = value; }
        }

        protected SWOT_MFG.FrmSCInsp FrmSCInsp;
        public SWOT_MFG.FrmSCInsp FrmSCInspsp
        {
            get { return FrmSCInsp; }
            set { FrmSCInsp = value; }
        }

        protected SWOT_MFG.FrmFinalInsp FrmFinalInsp;
        public SWOT_MFG.FrmFinalInsp FrmFinalInspsp
        {
            get { return FrmFinalInsp; }
            set { FrmFinalInsp = value; }
        }
        protected SWOT_MFG.FrmPreDeliveryInsp FrmPreDeliveryInsp;
        public SWOT_MFG.FrmPreDeliveryInsp FrmPreDeliveryInspsp
        {
            get { return FrmPreDeliveryInsp; }
            set { FrmPreDeliveryInsp = value; }
        }
        protected SWOT_MFG.FrmInternalFinalInspection FrmInternalFinalInspection;
        public SWOT_MFG.FrmInternalFinalInspection FrmInternalFinalInspectionsp
        {
            get { return FrmInternalFinalInspection; }
            set { FrmInternalFinalInspection = value; }
        }

        //Report//

        protected SWOT_MFG.FrmInsPending FrmInsPending;
        public SWOT_MFG.FrmInsPending FrmInsPendingSp
        {
            get { return FrmInsPending; }
            set { FrmInsPending = value; }
        }

        protected SWOT_MFG.FrmSummaryRpts frmsubinsprpt;
        public SWOT_MFG.FrmSummaryRpts frmsubinsprptsp
        {
            get { return frmsubinsprpt; }
            set { frmsubinsprpt = value; }
        }


        protected SWOT_MFG.FrmQualityratingforVendor FrmQualityratingforVendor;
        public SWOT_MFG.FrmQualityratingforVendor FrmQualityratingforVendorSp
        {
            get { return FrmQualityratingforVendor; }
            set { FrmQualityratingforVendor = value; }
        }

        protected SWOT_MFG.FrmMatRetSum FrmMatRetSum;
        public SWOT_MFG.FrmMatRetSum FrmMatRetSumSp
        {
            get { return FrmMatRetSum; }
            set { FrmMatRetSum = value; }
        }

        #endregion

        #region R&D

        protected SWOT_MFG.FrmRandDSupEnq FrmRandDSupEnq;
        public SWOT_MFG.FrmRandDSupEnq FrmRandDSupEnqSp
        {
            get { return FrmRandDSupEnq; }
            set { FrmRandDSupEnq = value; }
        }

        protected SWOT_MFG.FrmRandDSupQuot FrmRandDSupQuot;
        public SWOT_MFG.FrmRandDSupQuot FrmRandDSupQuotSp
        {
            get { return FrmRandDSupQuot; }
            set { FrmRandDSupQuot = value; }
        }

        protected SWOT_MFG.FrmRandDPOSupplier FrmRandDPOSupplier;
        public SWOT_MFG.FrmRandDPOSupplier FrmRandDPOSupplierSp
        {
            get { return FrmRandDPOSupplier; }
            set { FrmRandDPOSupplier = value; }
        }

        protected SWOT_MFG.FrmRandDSuppPOAmd FrmRandDSuppPOAmd;
        public SWOT_MFG.FrmRandDSuppPOAmd FrmRandDSuppPOAmdSp
        {
            get { return FrmRandDSuppPOAmd; }
            set { FrmRandDSuppPOAmd = value; }
        }

        protected SWOT_MFG.FrmRnDSupSch FrmRnDSupSch;
        public SWOT_MFG.FrmRnDSupSch FrmRnDSupSchSp
        {
            get { return FrmRnDSupSch; }
            set { FrmRnDSupSch = value; }
        }

        protected SWOT_MFG.FrmRnDSupGrn FrmRnDSupGrn;
        public SWOT_MFG.FrmRnDSupGrn FrmRnDSupGrnSp
        {
            get { return FrmRnDSupGrn; }
            set { FrmRnDSupGrn = value; }
        }

        protected SWOT_MFG.FrmRnDRecInsp FrmRnDRecInsp;
        public SWOT_MFG.FrmRnDRecInsp FrmRnDRecInspSp
        {
            get { return FrmRnDRecInsp; }
            set { FrmRnDRecInsp = value; }
        }

        protected SWOT_MFG.FrmRnDJobOrder FrmRnDJobOrder;
        public SWOT_MFG.FrmRnDJobOrder FrmRnDJobOrderSp
        {
            get { return FrmRnDJobOrder; }
            set { FrmRnDJobOrder = value; }
        }

        protected SWOT_MFG.FrmRnDJobCard FrmRnDJobCard;
        public SWOT_MFG.FrmRnDJobCard FrmRnDJobCardSp
        {
            get { return FrmRnDJobCard; }
            set { FrmRnDJobCard = value; }
        }

        protected SWOT_MFG.FrmRnDJobInitiationNote FrmRnDJobInitiationNote;
        public SWOT_MFG.FrmRnDJobInitiationNote FrmRnDJobInitiationNoteSp
        {
            get { return FrmRnDJobInitiationNote; }
            set { FrmRnDJobInitiationNote = value; }
        }

        #endregion

        #region Excise

        protected SWOT_MFG.FrmRG23APartII FrmRG23APartII;
        public SWOT_MFG.FrmRG23APartII FrmRG23APartIIsp
        {
            get { return FrmRG23APartII; }
            set { FrmRG23APartII = value; }
        }

        protected SWOT_MFG.FrmRG23AI FrmRG23AI;
        public SWOT_MFG.FrmRG23AI FrmRG23AISp
        {
            get { return FrmRG23AI; }
            set { FrmRG23AI = value; }
        }
        protected SWOT_MFG.FrmER1 FrmER1;
        public SWOT_MFG.FrmER1 FrmER1Sp
        {
            get { return FrmER1; }
            set { FrmER1 = value; }
        }
        protected SWOT_MFG.FrmAnnexureI FrmAnnexureI;
        public SWOT_MFG.FrmAnnexureI FrmAnnexureISp
        {
            get { return FrmAnnexureI; }
            set { FrmAnnexureI = value; }
        }

        protected SWOT_MFG.FrmAnnexureII FrmAnnexureII;
        public SWOT_MFG.FrmAnnexureII FrmAnnexureIISp
        {
            get { return FrmAnnexureII; }
            set { FrmAnnexureII = value; }
        }
        protected SWOT_MFG.FrmRG23CII FrmRG23CII;
        public SWOT_MFG.FrmRG23CII FrmRG23CIISp
        {
            get { return FrmRG23CII; }
            set { FrmRG23CII = value; }
        }
        protected SWOT_MFG.FrmRG23C FrmRG23C;
        public SWOT_MFG.FrmRG23C FrmRG23CSp
        {
            get { return FrmRG23C; }
            set { FrmRG23C = value; }
        }

        protected SWOT_MFG.FrmPLA FrmPLA;
        public SWOT_MFG.FrmPLA FrmPLASp
        {
            get { return FrmPLA; }
            set { FrmPLA = value; }
        }

        #endregion

        #region marketing


        //protected SWOT_MFG.frmSalesAnnualTarget Annualtarget;
        //public SWOT_MFG.frmSalesAnnualTarget AnnualtargetSp
        //{
        //    get { return Annualtarget; }
        //    set { Annualtarget = value; }
        //}

        protected SWOT_MFG.FrmCustItemMap FrmCustItemMap;
        public SWOT_MFG.FrmCustItemMap FrmCustItemMapSp
        {
            get { return FrmCustItemMap; }
            set { FrmCustItemMap = value; }
        }
        protected SWOT_MFG.FrmSalesStructue SalesStructue;
        public SWOT_MFG.FrmSalesStructue SalesStructuesp
        {
            get { return SalesStructue; }
            set { SalesStructue = value; }
        }

        protected SWOT_MFG.FrmChainStore FrmChainStore;
        public SWOT_MFG.FrmChainStore FrmChainStoreSp
        {
            get { return FrmChainStore; }
            set { FrmChainStore = value; }
        }

        //protected SWOT_MFG.JCForeCast JCForeCast;
        //public SWOT_MFG.JCForeCast JCForeCastSp
        //{
        //    get { return JCForeCast; }
        //    set { JCForeCast = value; }
        //}
        protected SWOT_MFG.CustEnquiry CustEnquiry;
        public SWOT_MFG.CustEnquiry CustEnquirySp
        {
            get { return CustEnquiry; }
            set { CustEnquiry = value; }
        }
        protected SWOT_MFG.FeasibilityStudy FeasibilityStudy;
        public SWOT_MFG.FeasibilityStudy FeasibilityStudySp
        {
            get { return FeasibilityStudy; }
            set { FeasibilityStudy = value; }
        }
        protected SWOT_MFG.FrmCostEstimation FrmCostEstimation;
        public SWOT_MFG.FrmCostEstimation FrmCostEstimationSp
        {
            get { return FrmCostEstimation; }
            set { FrmCostEstimation = value; }
        }
        protected SWOT_MFG.FrmCustomerQuot FrmCustomerQuot;
        public SWOT_MFG.FrmCustomerQuot FrmCustomerQuotSp
        {
            get { return FrmCustomerQuot; }
            set { FrmCustomerQuot = value; }
        }
        protected SWOT_MFG.WorkOrder WorkOrder;
        public SWOT_MFG.WorkOrder WorkOrderSp
        {
            get { return WorkOrder; }
            set { WorkOrder = value; }
        }
        protected SWOT_MFG.WorkOrderAmendMent WorkOrderAmendMent;
        public SWOT_MFG.WorkOrderAmendMent WorkOrderAmendMentSp
        {
            get { return WorkOrderAmendMent; }
            set { WorkOrderAmendMent = value; }
        }
        protected SWOT_MFG.MonthlySchedule MonthlySchedule;
        public SWOT_MFG.MonthlySchedule MonthlyScheduleSp
        {
            get { return MonthlySchedule; }
            set { MonthlySchedule = value; }
        }
        protected SWOT_MFG.FrmTentativeSch FrmTentativeSch;
        public SWOT_MFG.FrmTentativeSch FrmTentativeSchSp
        {
            get { return FrmTentativeSch; }
            set { FrmTentativeSch = value; }
        }
        protected SWOT_MFG.ScheduleAmendment ScheduleAmendment;
        public SWOT_MFG.ScheduleAmendment ScheduleAmendmentSp
        {
            get { return ScheduleAmendment; }
            set { ScheduleAmendment = value; }
        }
        protected SWOT_MFG.FrmDespatchPlan FrmDespatchPlan;
        public SWOT_MFG.FrmDespatchPlan FrmDespatchPlanSp
        {
            get { return FrmDespatchPlan; }
            set { FrmDespatchPlan = value; }
        }
        protected SWOT_MFG.FrmDC FrmDC;
        public SWOT_MFG.FrmDC FrmDCSp
        {
            get { return FrmDC; }
            set { FrmDC = value; }
        }
        protected SWOT_MFG.frmInvoice frmInvoice;
        public SWOT_MFG.frmInvoice frmInvoiceSp
        {
            get { return frmInvoice; }
            set { frmInvoice = value; }
        }
        protected SWOT_MFG.FrmWOInvPndRpt FrmWOInvPndRpt;
        public SWOT_MFG.FrmWOInvPndRpt FrmWOInvPndRptSp
        {
            get { return FrmWOInvPndRpt; }
            set { FrmWOInvPndRpt = value; }
        }
        protected SWOT_MFG.FrmSchDesRpt FrmSchDesRpt;
        public SWOT_MFG.FrmSchDesRpt FrmSchDesRptSp
        {
            get { return FrmSchDesRpt; }
            set { FrmSchDesRpt = value; }
        }

        #endregion

        protected SWOT_MFG.FrmRuleEngine FrmRuleEngine;
        public SWOT_MFG.FrmRuleEngine FrmRuleEngineSp
        {
            get { return FrmRuleEngine; }
            set { FrmRuleEngine = value; }
        }

        #region Machine Maintenance
        protected SWOT_MFG.FrmMainType FrmMainType;
        public SWOT_MFG.FrmMainType FrmMainTypesp
        {
            get { return FrmMainType; }
            set { FrmMainType = value; }
        }

        protected SWOT_MFG.FrmMacChkList FrmMacChkList;
        public SWOT_MFG.FrmMacChkList FrmMacChkListsp
        {
            get { return FrmMacChkList; }
            set { FrmMacChkList = value; }
        }
        protected SWOT_MFG.FrmEmployeeAssigning FrmEmployeeAssigning;
        public SWOT_MFG.FrmEmployeeAssigning FrmEmployeeAssigningSp
        {
            get { return FrmEmployeeAssigning; }
            set { FrmEmployeeAssigning = value; }
        }
        protected SWOT_MFG.FrmMaintenanceSch FrmMaintenanceSch;
        public SWOT_MFG.FrmMaintenanceSch FrmMaintenanceSchSp
        {
            get { return FrmMaintenanceSch; }
            set { FrmMaintenanceSch = value; }
        }
        protected SWOT_MFG.FrmMaintanenceItem FrmMaintain;
        public SWOT_MFG.FrmMaintanenceItem FrmMaintainsp
        {
            get { return FrmMaintain; }
            set { FrmMaintain = value; }
        }
        protected SWOT_MFG.FrmAssignmentConfirmation FrmAssigningmentConfirmation;
        public SWOT_MFG.FrmAssignmentConfirmation FrmAssigningmentConfirmationSp
        {
            get { return FrmAssigningmentConfirmation; }
            set { FrmAssigningmentConfirmation = value; }
        }
        protected SWOT_MFG.FrmMacVsChkListMap FrmMacVsChkListMap;
        public SWOT_MFG.FrmMacVsChkListMap FrmMacVsChkListMapsp
        {
            get { return FrmMacVsChkListMap; }
            set { FrmMacVsChkListMap = value; }
        }

        protected SWOT_MFG.FrmSpare FrmSpare;
        public SWOT_MFG.FrmSpare FrmSpareSp
        {
            get { return FrmSpare; }
            set { FrmSpare = value; }
        }

        protected SWOT_MFG.FrmMainReason FrmMainReason;
        public SWOT_MFG.FrmMainReason FrmMainReasonSp
        {
            get { return FrmMainReason; }
            set { FrmMainReason = value; }
        }

        protected SWOT_MFG.FrmMacBrkDownMain FrmMacBrkDownMain;
        public SWOT_MFG.FrmMacBrkDownMain FrmMacBrkDownMainSp
        {
            get { return FrmMacBrkDownMain; }
            set { FrmMacBrkDownMain = value; }
        }

        protected SWOT_MFG.FrmMacBrkReq FrmMacBrkReq;
        public SWOT_MFG.FrmMacBrkReq FrmMacBrkReqSp
        {
            get { return FrmMacBrkReq; }
            set { FrmMacBrkReq = value; }
        }



        protected SWOT_MFG.FrmMaintenanceScheduleConf FrmMaintenanceScheduleConf;
        public SWOT_MFG.FrmMaintenanceScheduleConf FrmMaintenanceScheduleConfSp
        {
            get { return FrmMaintenanceScheduleConf; }
            set { FrmMaintenanceScheduleConf = value; }
        }

        #endregion

        protected SWOT_MFG.FrmGrade FrmGrade;
        public SWOT_MFG.FrmGrade FrmGradesp
        {
            get { return FrmGrade; }
            set { FrmGrade = value; }
        }

        protected SWOT_MFG.FrmStandard FrmStandard;
        public SWOT_MFG.FrmStandard FrmStandardSp
        {
            get { return FrmStandard; }
            set { FrmStandard = value; }
        }

        #region Costing

        protected SWOT_MFG.FrmMaterialCategory FrmMaterialCategory;
        public SWOT_MFG.FrmMaterialCategory FrmMaterialCategorySp
        {
            get { return FrmMaterialCategory; }
            set { FrmMaterialCategory = value; }
        }

        protected SWOT_MFG.FrmCustomerSupplies FrmCustomerSupplies;
        public SWOT_MFG.FrmCustomerSupplies FrmCustomerSuppliesSP
        {
            get { return FrmCustomerSupplies; }
            set { FrmCustomerSupplies = value; }
        }

        protected SWOT_MFG.Competitor_Price_Details Competitor_Price_Details;
        public SWOT_MFG.Competitor_Price_Details CompetitorPriceDetailsSp
        {
            get { return Competitor_Price_Details; }
            set { Competitor_Price_Details = value; }
        }

        protected SWOT_MFG.FrmBomNew FrmBomNew;
        public SWOT_MFG.FrmBomNew FrmBomNewSp
        {
            get { return FrmBomNew; }
            set { FrmBomNew = value; }
        }

        protected SWOT_MFG.FrmGeneralStandard FrmGeneralStandard;
        public SWOT_MFG.FrmGeneralStandard FrmGeneralStandardSp
        {
            get { return FrmGeneralStandard; }
            set { FrmGeneralStandard = value; }
        }

        protected SWOT_MFG.frmMatMast frmMatMast;
        public SWOT_MFG.frmMatMast frmMatMastSp
        {
            get { return frmMatMast; }
            set { frmMatMast = value; }
        }

        protected SWOT_MFG.frmRawMatStds frmRawMatStds;
        public SWOT_MFG.frmRawMatStds frmRawMatStdsSp
        {
            get { return frmRawMatStds; }
            set { frmRawMatStds = value; }
        }

        protected SWOT_MFG.ProductPrice ProductPrice;
        public SWOT_MFG.ProductPrice ProductPriceSp
        {
            get { return ProductPrice; }
            set { ProductPrice = value; }
        }

        #endregion

        protected SWOT_MFG.FrmProductionGrn FrmProductionGrn;
        public SWOT_MFG.FrmProductionGrn FrmProductionGrnsp
        {
            get { return FrmProductionGrn; }
            set { FrmProductionGrn = value; }
        }

        protected SWOT_MFG.RotationalShiftReport RotationalShiftReport;
        public SWOT_MFG.RotationalShiftReport RotationalShiftReportSp
        {
            get { return RotationalShiftReport; }
            set { RotationalShiftReport = value; }
        }

        protected SWOT_MFG.EmployeeReport EmployeeReport;
        public SWOT_MFG.EmployeeReport EmployeeReportSp
        {
            get { return EmployeeReport; }
            set { EmployeeReport = value; }
        }

        protected SWOT_MFG.FrmShiftChangeMaster ShiftChangeMaster;
        public SWOT_MFG.FrmShiftChangeMaster ShiftChangeMasterSp
        {
            get { return ShiftChangeMaster; }
            set { ShiftChangeMaster = value; }
        }

        protected SWOT_MFG.FrmBomCost FrmBomCost;
        public SWOT_MFG.FrmBomCost FrmBomCostSp
        {
            get { return FrmBomCost; }
            set { FrmBomCost = value; }
        }

        protected SWOT_MFG.FrmLoanOutStandRpt FrmLoanOutStandRpt;
        public SWOT_MFG.FrmLoanOutStandRpt FrmLoanOutStandRptSp
        {
            get { return FrmLoanOutStandRpt; }
            set { FrmLoanOutStandRpt = value; }
        }

        protected SWOT_MFG.FrmStockValuationWeight FrmStockValuationWeight;
        public SWOT_MFG.FrmStockValuationWeight FrmStockValuationWeightSp
        {
            get { return FrmStockValuationWeight; }
            set { FrmStockValuationWeight = value; }
        }

        protected SWOT_MFG.frmPurchasereturn frmPurchasereturn;
        public SWOT_MFG.frmPurchasereturn frmPurchasereturnSp
        {
            get { return frmPurchasereturn; }
            set { frmPurchasereturn = value; }
        }
        protected SWOT_MFG.FrmSubGroupCost FrmSubGroupCost;
        public SWOT_MFG.FrmSubGroupCost FrmSubGroupCostSP
        {
            get { return FrmSubGroupCost; }
            set { FrmSubGroupCost = value; }
        }

        protected SWOT_MFG.FrmMainGroupMasterCost FrmMainGroupMasterCost;
        public SWOT_MFG.FrmMainGroupMasterCost FrmMainGroupMasterCostSp
        {
            get { return FrmMainGroupMasterCost; }
            set { FrmMainGroupMasterCost = value; }
        }

        protected SWOT_MFG.CashEntry CashEntry;
        public SWOT_MFG.CashEntry CashEntrySp
        {
            get { return CashEntry; }
            set { CashEntry = value; }
        }
        protected SWOT_MFG.FrmShearingLayout FrmShearingLayout;
        public SWOT_MFG.FrmShearingLayout FrmShearingLayoutSp
        {
            get { return FrmShearingLayout; }
            set { FrmShearingLayout = value; }
        }

        protected SWOT_MFG.frmPartyExpensesUpload frmPartyExpensesUpload;
        public SWOT_MFG.frmPartyExpensesUpload frmPartyExpensesUploadSp
        {
            get { return frmPartyExpensesUpload; }
            set { frmPartyExpensesUpload = value; }
        }

        protected SWOT_MFG.OtherIncomeUpload OtherIncomeUpload;
        public SWOT_MFG.OtherIncomeUpload OtherIncomeUploadSp
        {
            get { return OtherIncomeUpload; }
            set { OtherIncomeUpload = value; }
        }

        protected SWOT_MFG.frmCustomerReturnUpload frmCustomerReturnUpload;
        public SWOT_MFG.frmCustomerReturnUpload frmCustomerReturnUploadSp
        {
            get { return frmCustomerReturnUpload; }
            set { frmCustomerReturnUpload = value; }
        }

        protected SWOT_MFG.frmCostHead frmCostHead;
        public SWOT_MFG.frmCostHead frmCostHeadSp
        {
            get { return frmCostHead; }
            set { frmCostHead = value; }
        }

        protected SWOT_MFG.frmAccountsExpense Expense;
        public SWOT_MFG.frmAccountsExpense ExpenseSp
        {
            get { return Expense; }
            set { Expense = value; }
        }
        protected SWOT_MFG.FrmPurchesBillEntryGST FrmPurchesBillEntryGST;
        public SWOT_MFG.FrmPurchesBillEntryGST FrmPurchesBillEntryGSTsp
        {
            get { return FrmPurchesBillEntryGST; }
            set { FrmPurchesBillEntryGST = value; }
        }
        protected SWOT_MFG.FrmImportPurchaseBillGST FrmImportPurchaseBillGST;
        public SWOT_MFG.FrmImportPurchaseBillGST FrmImportPurchaseBillGSTCls
        {
            get { return FrmImportPurchaseBillGST; }
            set { FrmImportPurchaseBillGST = value; }
        }
        protected SWOT_MFG.FrmExpenseJournalGST FrmExpenseJournalGST;
        public SWOT_MFG.FrmExpenseJournalGST FrmExpenseJournalGSTsp
        {
            get { return FrmExpenseJournalGST; }
            set { FrmExpenseJournalGST = value; }
        }
        protected SWOT_MFG.FrmSalesSummaryReport FrmSalesSummaryReport;
        public SWOT_MFG.FrmSalesSummaryReport FrmSalesSummaryReportSp
        {
            get { return FrmSalesSummaryReport; }
            set { FrmSalesSummaryReport = value; }
        }
        protected SWOT_MFG.FrmPurchaseSummaryReport FrmPurchaseSummaryReport;
        public SWOT_MFG.FrmPurchaseSummaryReport FrmPurchaseSummaryReportSp
        {
            get { return FrmPurchaseSummaryReport; }
            set { FrmPurchaseSummaryReport = value; }
        }
        protected SWOT_MFG.FrmQualitySummaryRpt FrmQualitySummaryRpt;
        public SWOT_MFG.FrmQualitySummaryRpt FrmQualitySummaryRptSp
        {
            get { return FrmQualitySummaryRpt; }
            set { FrmQualitySummaryRpt = value; }
        }
        protected SWOT_MFG.FrmProductionSummaryRpt FrmProductionSummaryRpt;
        public SWOT_MFG.FrmProductionSummaryRpt FrmProductionSummaryRptSp
        {
            get { return FrmProductionSummaryRpt; }
            set { FrmProductionSummaryRpt = value; }
        }
        protected SWOT_MFG.FrmGrnWiseStockNew FrmGrnWiseStockNew;
        public SWOT_MFG.FrmGrnWiseStockNew FrmGrnWiseStockNewsp
        {
            get { return FrmGrnWiseStockNew; }
            set { FrmGrnWiseStockNew = value; }
        }
        protected SWOT_MFG.SalaryProcessCumRpt SalaryProcessCumRpt;
        public SWOT_MFG.SalaryProcessCumRpt SalaryProcessCumRptSp
        {
            get { return SalaryProcessCumRpt; }
            set { SalaryProcessCumRpt = value; }
        }
        protected SWOT_MFG.FrmPartConversion FrmPartConversion;
        public SWOT_MFG.FrmPartConversion FrmPartConversionSp
        {
            get { return FrmPartConversion; }
            set { FrmPartConversion = value; }
        }
        protected SWOT_MFG.FrmUnApprovedVendorMapping FrmUnApprovedVendorMapping;
        public SWOT_MFG.FrmUnApprovedVendorMapping FrmUnApprovedVendorMappingsp
        {
            get { return FrmUnApprovedVendorMapping; }
            set { FrmUnApprovedVendorMapping = value; }
        }
        protected SWOT_MFG.FrmNPDPrdEnt FrmNPDPrdEnt;
        public SWOT_MFG.FrmNPDPrdEnt FrmNPDPrdEntsp
        {
            get { return FrmNPDPrdEnt; }
            set { FrmNPDPrdEnt = value; }
        }
        protected SWOT_MFG.FrmHundiGRNPendingReport FrmHundiGRNPendingReport;
        public SWOT_MFG.FrmHundiGRNPendingReport FrmHundiGRNPendingReportsp
        {
            get { return FrmHundiGRNPendingReport; }
            set { FrmHundiGRNPendingReport = value; }
        }
        protected SWOT_MFG.FrmProductionEntryRpt FrmProductionEntryRpt;
        public SWOT_MFG.FrmProductionEntryRpt FrmProductionEntryRptsp
        {
            get { return FrmProductionEntryRpt; }
            set { FrmProductionEntryRpt = value; }
        }
        protected SWOT_MFG.SalesInvoiceReport SalesInvoiceReport;
        public SWOT_MFG.SalesInvoiceReport SalesInvoiceReportsp
        {
            get { return SalesInvoiceReport; }
            set { SalesInvoiceReport = value; }
        }
        protected SWOT_MFG.CustReceiptRpt CustReceiptRpt;
        public SWOT_MFG.CustReceiptRpt CustReceiptRptsp
        {
            get { return CustReceiptRpt; }
            set { CustReceiptRpt = value; }

        }
        protected SWOT_MFG.InvoiceAutoGenRpt InvoiceAutoGenRpt;
        public SWOT_MFG.InvoiceAutoGenRpt InvoiceAutoGenRptsp
        {
            get { return InvoiceAutoGenRpt; }
            set { InvoiceAutoGenRpt = value; }
        }

        protected SWOT_MFG.FrmKanbanClose KanbanClose;
        public SWOT_MFG.FrmKanbanClose KanbanCloseSp
        {
            get { return KanbanClose; }
            set { KanbanClose = value; }
        }
        protected SWOT_MFG.FrmNonCustomerReceivable FrmNonCustomerReceivable;
        public SWOT_MFG.FrmNonCustomerReceivable FrmNonCustomerReceivablesp
        {
            get { return FrmNonCustomerReceivable; }
            set { FrmNonCustomerReceivable = value; }
        }
        protected SWOT_MFG.FrmNonSupplierPayable FrmNonSupplierPayable;
        public SWOT_MFG.FrmNonSupplierPayable FrmNonSupplierPayablesp
        {
            get { return FrmNonSupplierPayable; }
            set { FrmNonSupplierPayable = value; }
        }
        protected SWOT_MFG.CustomerGrnVsDcLedger CustomerGrnVsDcLedger;
        public SWOT_MFG.CustomerGrnVsDcLedger CustomerGrnVsDcLedgersp
        {
            get { return CustomerGrnVsDcLedger; }
            set { CustomerGrnVsDcLedger = value; }
        }
        protected SWOT_MFG.FrmDefectAnalysis FrmDefectAnalysis;
        public SWOT_MFG.FrmDefectAnalysis FrmDefectAnalysissp
        {
            get { return FrmDefectAnalysis; }
            set { FrmDefectAnalysis = value; }
        }
        protected SWOT_MFG.frmFgCoverage frmFgCoverage;
        public SWOT_MFG.frmFgCoverage frmFgCoveragesp
        {
            get { return frmFgCoverage; }
            set { frmFgCoverage = value; }
        }
        protected SWOT_MFG.FrmVendorScheduleSummaryRep FrmVendorScheduleSummaryRep;
        public SWOT_MFG.FrmVendorScheduleSummaryRep FrmVendorScheduleSummaryRepsp
        {
            get { return FrmVendorScheduleSummaryRep; }
            set { FrmVendorScheduleSummaryRep = value; }
        }
        protected SWOT_MFG.FrmPoVsGRNAgeing FrmPoVsGRNAgeing;
        public SWOT_MFG.FrmPoVsGRNAgeing FrmPoVsGRNAgeingsp
        {
            get { return FrmPoVsGRNAgeing; }
            set { FrmPoVsGRNAgeing = value; }
        }
        protected SWOT_MFG.FrmDisAssemblyEntry FrmDisAssemblyEntry;
        public SWOT_MFG.FrmDisAssemblyEntry FrmDisAssemblyEntrySP
        {
            get { return FrmDisAssemblyEntry; }
            set { FrmDisAssemblyEntry = value; }
        }
        protected SWOT_MFG.FrmFamilyMapping FrmFamilyMapping;
        public SWOT_MFG.FrmFamilyMapping FrmFamilyMappingSp
        {
            get { return FrmFamilyMapping; }
            set { FrmFamilyMapping = value; }
        }
        protected SWOT_MFG.ReceiptSummary ReceiptSummary;
        public SWOT_MFG.ReceiptSummary ReceiptSummarySp
        {
            get { return ReceiptSummary; }
            set { ReceiptSummary = value; }
        }

        protected SWOT_MFG.FrmMachineWiseProductionEnt FrmMachineWiseProductionEnt;
        public SWOT_MFG.FrmMachineWiseProductionEnt FrmMachineWiseProductionEntSp
        {
            get { return FrmMachineWiseProductionEnt; }
            set { FrmMachineWiseProductionEnt = value; }
        }
        protected SWOT_MFG.FrmProductionItemSummaryReport FrmProductionItemSummaryReport;
        public SWOT_MFG.FrmProductionItemSummaryReport FrmProductionItemSummaryReportSp
        {
            get { return FrmProductionItemSummaryReport; }
            set { FrmProductionItemSummaryReport = value; }
        }
        protected SWOT_MFG.FrmSkillUpdate FrmSkillUpdate;
        public SWOT_MFG.FrmSkillUpdate FrmSkillUpdateSp
        {
            get { return FrmSkillUpdate; }
            set { FrmSkillUpdate = value; }
        }
        protected SWOT_MFG.FrmSkillMatrixReport FrmSkillMatrixReport;
        public SWOT_MFG.FrmSkillMatrixReport FrmSkillMatrixReportSp
        {
            get { return FrmSkillMatrixReport; }
            set { FrmSkillMatrixReport = value; }
        }
        protected SWOT_MFG.FrmSkillMaster FrmSkillMaster;
        public SWOT_MFG.FrmSkillMaster FrmSkillMasterSp
        {
            get { return FrmSkillMaster; }
            set { FrmSkillMaster = value; }
        }


        protected SWOT_MFG.FrmMaintenanceSchNew FrmMaintenanceSchNew;
        public SWOT_MFG.FrmMaintenanceSchNew FrmMaintenanceSchNewSp
        {
            get { return FrmMaintenanceSchNew; }
            set { FrmMaintenanceSchNew = value; }
        }
        protected SWOT_MFG.FrmCashExpenses FrmCashExpenses;
        public SWOT_MFG.FrmCashExpenses FrmCashExpensesSp
        {
            get { return FrmCashExpenses; }
            set { FrmCashExpenses = value; }
        }
        protected SWOT_MFG.FrmOperationStageWiseReport FrmOperationStageWiseReport;
        public SWOT_MFG.FrmOperationStageWiseReport FrmOperationStageWiseReportsp
        {
            get { return FrmOperationStageWiseReport; }
            set { FrmOperationStageWiseReport = value; }
        }
        protected SWOT_MFG.OperatorwiseOperation OperatorwiseOperation;
        public SWOT_MFG.OperatorwiseOperation OperatorwiseOperationSp
        {
            get { return OperatorwiseOperation; }
            set { OperatorwiseOperation = value; }
        }
        protected SWOT_MFG.ItemMasterTemplate ItemMasterTemplate;
        public SWOT_MFG.ItemMasterTemplate ItemMasterTemplateSp
        {
            get { return ItemMasterTemplate; }
            set { ItemMasterTemplate = value; }
        }
        protected SWOT_MFG.FrmMaintenancePlanConfirmation FrmMaintenancePlanConfirmation;
        public SWOT_MFG.FrmMaintenancePlanConfirmation FrmMaintenancePlanConfirmationSp
        {
            get { return FrmMaintenancePlanConfirmation; }
            set { FrmMaintenancePlanConfirmation = value; }
        }
        protected SWOT_MFG.FrmMeterReadingdetails FrmMeterReadingdetails;
        public SWOT_MFG.FrmMeterReadingdetails FrmMeterReadingdetailsSp
        {
            get { return FrmMeterReadingdetails; }
            set { FrmMeterReadingdetails = value; }
        }
        protected SWOT_MFG.FrmProductionTarget FrmMTTRMTBRTarget;
        public SWOT_MFG.FrmProductionTarget FrmMTTRMTBRTargetSp
        {
            get { return FrmMTTRMTBRTarget; }
            set { FrmMTTRMTBRTarget = value; }
        }
        protected SWOT_MFG.FrmMeterReadingReport FrmMeterReadingReport;
        public SWOT_MFG.FrmMeterReadingReport FrmMeterReadingReportSp
        {
            get { return FrmMeterReadingReport; }
            set { FrmMeterReadingReport = value; }
        }
        protected SWOT_MFG.FrmBreakDownReport FrmBreakDownReport;
        public SWOT_MFG.FrmBreakDownReport FrmBreakDownReportSp
        {
            get { return FrmBreakDownReport; }
            set { FrmBreakDownReport = value; }
        }
        protected SWOT_MFG.InvoiceCostingReport InvoiceCostingReport;
        public SWOT_MFG.InvoiceCostingReport InvoiceCostingReportSP
        {
            get { return InvoiceCostingReport; }
            set { InvoiceCostingReport = value; }
        }
        protected SWOT_MFG.FrmStockValueReportN FrmStockValueReportN;
        public SWOT_MFG.FrmStockValueReportN FrmStockValueReportNSP
        {
            get { return FrmStockValueReportN; }
            set { FrmStockValueReportN = value; }
        }

        protected SWOT_MFG.FrmFlowProcessEnquiry FrmFlowProcessEnquiry;
        public SWOT_MFG.FrmFlowProcessEnquiry FrmFlowProcessEnquirySP
        {
            get { return FrmFlowProcessEnquiry; }
            set { FrmFlowProcessEnquiry = value; }
        }

        protected SWOT_MFG.FrmMTBFReport FrmMTBFReport;
        public SWOT_MFG.FrmMTBFReport FrmMTBFReportSp
        {
            get { return FrmMTBFReport; }
            set { FrmMTBFReport = value; }
        }
        protected SWOT_MFG.FrmUpTimeReport FrmUpTimeReport;
        public SWOT_MFG.FrmUpTimeReport FrmUpTimeReportSp
        {
            get { return FrmUpTimeReport; }
            set { FrmUpTimeReport = value; }
        }
        protected SWOT_MFG.FrmMacBrkDownMainAcknowledge FrmMacBrkDownMainAcknowledge;
        public SWOT_MFG.FrmMacBrkDownMainAcknowledge FrmMacBrkDownMainAcknowledgeSp
        {
            get { return FrmMacBrkDownMainAcknowledge; }
            set { FrmMacBrkDownMainAcknowledge = value; }
        }
        protected SWOT_MFG.FrmTermsCondition FrmTermsCondition;
        public SWOT_MFG.FrmTermsCondition FrmTermsConditionSp
        {
            get { return FrmTermsCondition; }
            set { FrmTermsCondition = value; }
        }
        protected SWOT_MFG.FrmPartConvertionSummaryRpt FrmPartConvertionSummaryRpt;
        public SWOT_MFG.FrmPartConvertionSummaryRpt FrmPartConvertionSummaryRptSp
        {
            get { return FrmPartConvertionSummaryRpt; }
            set { FrmPartConvertionSummaryRpt = value; }
        }
        protected SWOT_MFG.FrmProductCostRpt FrmProductCostRpt;
        public SWOT_MFG.FrmProductCostRpt FrmProductCostRptSp
        {
            get { return FrmProductCostRpt; }
            set { FrmProductCostRpt = value; }
        }
        //protected SWOT_MFG.FrmNPDPartMaster FrmNPDPartMaster;
        //public SWOT_MFG.FrmNPDPartMaster FrmNPDPartMasterSp
        //{
        //    get { return FrmNPDPartMaster; }
        //    set { FrmNPDPartMaster = value; }
        //}
        protected SWOT_MFG.FrmFeasibilityReviewRep FrmFeasibilityReviewRep;
        public SWOT_MFG.FrmFeasibilityReviewRep FrmFeasibilityReviewRepSp
        {
            get { return FrmFeasibilityReviewRep; }
            set { FrmFeasibilityReviewRep = value; }

        }
        protected SWOT_MFG.QuotationApproval QuotationApproval;
        public SWOT_MFG.QuotationApproval QuotationApprovalSp
        {
            get { return QuotationApproval; }
            set { QuotationApproval = value; }

        }

        protected SWOT_MFG.FrmBomEnquiry FrmBomEnquiry;
        public SWOT_MFG.FrmBomEnquiry FrmBomEnquirySp
        {
            get { return FrmBomEnquiry; }
            set { FrmBomEnquiry = value; }

        }
        protected SWOT_MFG.FrmFeasibilityRegister FrmFeasibilityRegister;
        public SWOT_MFG.FrmFeasibilityRegister FrmFeasibilityRegisterSp
        {
            get { return FrmFeasibilityRegister; }
            set { FrmFeasibilityRegister = value; }

        }
        protected SWOT_MFG.ItemSpec ItemSpec;
        public SWOT_MFG.ItemSpec ItemSpecSp
        {
            get { return ItemSpec; }
            set { ItemSpec = value; }
        }


        protected SWOT_MFG.FrmPV FrmPV;
        public SWOT_MFG.FrmPV FrmPVSp
        {
            get { return FrmPV; }
            set { FrmPV = value; }
        }

        protected SWOT_MFG.FrmPLCP FrmPLCP;
        public SWOT_MFG.FrmPLCP FrmPLCPSp
        {
            get { return FrmPLCP; }
            set { FrmPLCP = value; }

        }

        protected SWOT_MFG.FrmBillOfMaterial FrmBillOfMaterial;
        public SWOT_MFG.FrmBillOfMaterial FrmBillOfMaterialSp
        {
            get { return FrmBillOfMaterial; }
            set { FrmBillOfMaterial = value; }
        }

        protected SWOT_MFG.FrmProcessInput FrmProcessInput;
        public SWOT_MFG.FrmProcessInput FrmProcessInputSp
        {
            get { return FrmProcessInput; }
            set { FrmProcessInput = value; }
        }

        protected SWOT_MFG.FrmNPDRiskAnalysis FrmNPDRiskAnalysis;
        public SWOT_MFG.FrmNPDRiskAnalysis FrmNPDRiskAnalysisSp
        {
            get { return FrmNPDRiskAnalysis; }
            set { FrmNPDRiskAnalysis = value; }
        }

        protected SWOT_MFG.FrmProcessSpecialChar FrmProcessSpecialChar;
        public SWOT_MFG.FrmProcessSpecialChar FrmProcessSpecialCharSp
        {
            get { return FrmProcessSpecialChar; }
            set { FrmProcessSpecialChar = value; }
        }
        protected SWOT_MFG.FrmPackingEvaluation FrmPackingEvaluation;
        public SWOT_MFG.FrmPackingEvaluation FrmPackingEvaluationSp
        {
            get { return FrmPackingEvaluation; }
            set { FrmPackingEvaluation = value; }
        }

        protected SWOT_MFG.FrmMSA FrmMSA;
        public SWOT_MFG.FrmMSA FrmMSASp
        {
            get { return FrmMSA; }
            set { FrmMSA = value; }
        }

        protected SWOT_MFG.FrmMeasurementSysPlan FrmMeasurementSysPlan;
        public SWOT_MFG.FrmMeasurementSysPlan FrmMeasurementSysPlanSp
        {
            get { return FrmMeasurementSysPlan; }
            set { FrmMeasurementSysPlan = value; }
        }

        protected SWOT_MFG.FrmCharacteristicMatrix FrmCharacteristicMatrix;
        public SWOT_MFG.FrmCharacteristicMatrix FrmCharacteristicMatrixSp
        {
            get { return FrmCharacteristicMatrix; }
            set { FrmCharacteristicMatrix = value; }
        }

        protected SWOT_MFG.FrmProcessNPDFlowChart FrmProcessNPDFlowChart;
        public SWOT_MFG.FrmProcessNPDFlowChart FrmProcessNPDFlowChartSp
        {
            get { return FrmProcessNPDFlowChart; }
            set { FrmProcessNPDFlowChart = value; }
        }



        protected SWOT_MFG.FrmPackingStandard FrmPackingStandard;
        public SWOT_MFG.FrmPackingStandard FrmPackingStandardSp
        {
            get { return FrmPackingStandard; }
            set { FrmPackingStandard = value; }
        }


        protected SWOT_MFG.FrmNPDTeamFeasbility FrmNPDTeamFeasbility;
        public SWOT_MFG.FrmNPDTeamFeasbility FrmNPDTeamFeasbilitySp
        {
            get { return FrmNPDTeamFeasbility; }
            set { FrmNPDTeamFeasbility = value; }
        }

        protected SWOT_MFG.FrmNETG FrmNETG;
        public SWOT_MFG.FrmNETG FrmNETGSp
        {
            get { return FrmNETG; }
            set { FrmNETG = value; }
        }
        protected SWOT_MFG.FrmFMEA FrmFMEA;
        public SWOT_MFG.FrmFMEA FrmFMEASp
        {
            get { return FrmFMEA; }
            set { FrmFMEA = value; }
        }

        protected SWOT_MFG.FrmCFT FrmCFT;
        public SWOT_MFG.FrmCFT FrmCFTSp
        {
            get { return FrmCFT; }
            set { FrmCFT = value; }
        }

        protected SWOT_MFG.FrmNPDProcessInput FrmNPDProcessInput;
        public SWOT_MFG.FrmNPDProcessInput FrmNPDProcessInputSp
        {
            get { return FrmNPDProcessInput; }
            set { FrmNPDProcessInput = value; }
        }
        protected SWOT_MFG.FrmAPQPMeasurables FrmAPQPMeasurables;
        public SWOT_MFG.FrmAPQPMeasurables FrmAPQPMeasurablesSp
        {
            get { return FrmAPQPMeasurables; }
            set { FrmAPQPMeasurables = value; }
        }

        protected SWOT_MFG.FrmTimingPlan FrmTimingPlan;
        public SWOT_MFG.FrmTimingPlan FrmTimingPlanSp
        {
            get { return FrmTimingPlan; }
            set { FrmTimingPlan = value; }
        }
        protected SWOT_MFG.FrmOrderReviewCheckList FrmOrderReviewCheckList;
        public SWOT_MFG.FrmOrderReviewCheckList FrmOrderReviewCheckListSp
        {
            get { return FrmOrderReviewCheckList; }
            set { FrmOrderReviewCheckList = value; }
        }
        protected SWOT_MFG.FrmNPDModulePartMaster FrmNPDModulePartMaster;
        public SWOT_MFG.FrmNPDModulePartMaster FrmNPDModulePartMasterSp
        {
            get { return FrmNPDModulePartMaster; }
            set { FrmNPDModulePartMaster = value; }
        }

        protected SWOT_MFG.FrmMachineMapping FrmMachineMapping;
        public SWOT_MFG.FrmMachineMapping FrmMachineMappingsp
        {
            get { return FrmMachineMapping; }
            set { FrmMachineMapping = value; }
        }
        protected SWOT_MFG.FrmBellowsReport FrmBellowsReport;
        public SWOT_MFG.FrmBellowsReport FrmBellowsReportsp
        {
            get { return FrmBellowsReport; }
            set { FrmBellowsReport = value; }
        }
        protected SWOT_MFG.InvoiceReportBellows InvoiceReportBellows;
        public SWOT_MFG.InvoiceReportBellows InvoiceReportBellowssp
        {
            get { return InvoiceReportBellows; }
            set { InvoiceReportBellows = value; }
        }
        protected SWOT_MFG.FrmDesignRegister FrmDesignRegister;
        public SWOT_MFG.FrmDesignRegister FrmDesignRegistersp
        {
            get { return FrmDesignRegister; }
            set { FrmDesignRegister = value; }
        }
        protected SWOT_MFG.FrmItemDrawingApp FrmItemDrawingApp;
        public SWOT_MFG.FrmItemDrawingApp FrmItemDrawingAppSp
        {
            get { return FrmItemDrawingApp; }
            set { FrmItemDrawingApp = value; }
        }
        protected SWOT_MFG.FrmMaterialCutList FrmMaterialCutList;
        public SWOT_MFG.FrmMaterialCutList FrmMaterialCutListsp
        {
            get { return FrmMaterialCutList; }
            set { FrmMaterialCutList = value; }
        }
        protected SWOT_MFG.CertificationList CertificationList;
        public SWOT_MFG.CertificationList CertificationListSp
        {
            get { return CertificationList; }
            set { CertificationList = value; }
        }

        protected SWOT_MFG.FrmOperationOrderMaster FrmOperationOrderMaster;
        public SWOT_MFG.FrmOperationOrderMaster FrmOperationOrderMasterSp
        {
            get { return FrmOperationOrderMaster; }
            set { FrmOperationOrderMaster = value; }
        }

        protected SWOT_MFG.FrmServicePoAmendmentGST FrmServicePoAmendmentGST;
        public SWOT_MFG.FrmServicePoAmendmentGST FrmServicePoAmendmentGSTSp
        {
            get { return FrmServicePoAmendmentGST; }
            set { FrmServicePoAmendmentGST = value; }
        }

        protected SWOT_MFG.FrmProductionProcess FrmProductionProcess;
        public SWOT_MFG.FrmProductionProcess FrmProductionProcessSp
        {
            get { return FrmProductionProcess; }
            set { FrmProductionProcess = value; }
        }

        protected SWOT_MFG.FrmScDcVsGrnRptNew FrmScDcVsGrnRptNew;
        public SWOT_MFG.FrmScDcVsGrnRptNew FrmScDcVsGrnRptNewSp
        {
            get { return FrmScDcVsGrnRptNew; }
            set { FrmScDcVsGrnRptNew = value; }
        }

        protected SWOT_MFG.FrmLeaveRequestApproval FrmLeaveRequestApproval;
        public SWOT_MFG.FrmLeaveRequestApproval FrmLeaveRequestApprovalSp
        {
            get { return FrmLeaveRequestApproval; }
            set { FrmLeaveRequestApproval = value; }
        }
        protected SWOT_MFG.FrmPermissionApproval FrmPermissionApproval;
        public SWOT_MFG.FrmPermissionApproval FrmPermissionApprovalSp
        {
            get { return FrmPermissionApproval; }
            set { FrmPermissionApproval = value; }
        }

        protected SWOT_MFG.FrmPurIndentBudget FrmPurIndentBudget;
        public SWOT_MFG.FrmPurIndentBudget FrmPurIndentBudgetSp
        {
            get { return FrmPurIndentBudget; }
            set { FrmPurIndentBudget = value; }
        }

        protected SWOT_MFG.FrmAppValueWise FrmAppValueWise;
        public SWOT_MFG.FrmAppValueWise FrmAppValueWiseSp
        {
            get { return FrmAppValueWise; }
            set { FrmAppValueWise = value; }
        }

        protected SWOT_MFG.FrmVendorRating FrmVendorRating;
        public SWOT_MFG.FrmVendorRating FrmVendorRatingSp
        {
            get { return FrmVendorRating; }
            set { FrmVendorRating = value; }
        }
        protected SWOT_MFG.FrmCNCProductionEntryNew FrmCNCProductionEntryNew;
        public SWOT_MFG.FrmCNCProductionEntryNew FrmCNCProductionEntryNewSp
        {
            get { return FrmCNCProductionEntryNew; }
            set { FrmCNCProductionEntryNew = value; }
        }
        protected SWOT_MFG.FrmODRequestEmp FrmODRequestEmp;
        public SWOT_MFG.FrmODRequestEmp FrmODRequestEmpSp
        {
            get { return FrmODRequestEmp; }
            set { FrmODRequestEmp = value; }
        }
        protected SWOT_MFG.FrmMachineIdealHours FrmMachineIdealHours;
        public SWOT_MFG.FrmMachineIdealHours FrmMachineIdealHoursSP
        {
            get { return FrmMachineIdealHours; }
            set { FrmMachineIdealHours = value; }
        }

        protected SWOT_MFG.FrmApprovalStatus FrmApprovalStatus;
        public SWOT_MFG.FrmApprovalStatus FrmApprovalStatusSP
        {
            get { return FrmApprovalStatus; }
            set { FrmApprovalStatus = value; }
        }
		protected SWOT_MFG.FrmScheduleApproval FrmScheduleApproval;
        public SWOT_MFG.FrmScheduleApproval FrmScheduleApprovalSp
        {
            get { return FrmScheduleApproval; }
            set { FrmScheduleApproval = value; }
        }
        protected SWOT_MFG.FrmCatMaster FrmCatMaster;
        public SWOT_MFG.FrmCatMaster FrmCatMasterSp
        {
            get { return FrmCatMaster; }
            set { FrmCatMaster = value; }
        }

        protected SWOT_MFG.Summary Summary;
        public SWOT_MFG.Summary SummarySp
        {
            get { return Summary; }
            set { Summary = value; }
        }


        protected SWOT_MFG.NestingTrans NestingTrans;
        public SWOT_MFG.NestingTrans NestingTransSp
        {
            get { return NestingTrans; }
            set { NestingTrans = value; }
        }

        protected SWOT_MFG.FrmJsonInvoice FrmJsonInvoice;
        public SWOT_MFG.FrmJsonInvoice FrmJsonInvoiceSp
        {
            get { return FrmJsonInvoice; }
            set { FrmJsonInvoice = value; }
        }

        protected SWOT_MFG.FrmPayrollJvMapping FrmPayrollJvMapping;
        public SWOT_MFG.FrmPayrollJvMapping FrmPayrollJvMappingSp
        {
            get { return FrmPayrollJvMapping; }
            set { FrmPayrollJvMapping = value; }
        }
        protected SWOT_MFG.FrmCompanyProfile FrmCompanyProfile;
        public SWOT_MFG.FrmCompanyProfile FrmCompanyProfileSp
        {
            get { return FrmCompanyProfile; }
            set { FrmCompanyProfile = value; }
        }
        protected SWOT_MFG.FrmInterviewFactors FrmInterviewFactors;
        public SWOT_MFG.FrmInterviewFactors FrmInterviewFactorsSp
        {
            get { return FrmInterviewFactors; }
            set { FrmInterviewFactors = value; }
        }
        protected SWOT_MFG.Frmterms Frmterms;
        public SWOT_MFG.Frmterms FrmtermsSp
        {
            get { return Frmterms; }
            set { Frmterms = value; }
        }
        protected SWOT_MFG.FrmInduction FrmInduction;
        public SWOT_MFG.FrmInduction FrmInductionSp
        {
            get { return FrmInduction; }
            set { FrmInduction = value; }
        }
        protected SWOT_MFG.FrmService FrmService;
        public SWOT_MFG.FrmService FrmServiceSp
        {
            get { return FrmService; }
            set { FrmService = value; }
        }

        protected SWOT_MFG.FrmPerformance FrmPerformance;
        public SWOT_MFG.FrmPerformance FrmPerformanceSp
        {
            get { return FrmPerformance; }
            set { FrmPerformance = value; }
        }

        protected SWOT_MFG.Frmconfirmation Frmconfirmation;
        public SWOT_MFG.Frmconfirmation FrmconfirmationSp
        {
            get { return Frmconfirmation; }
            set { Frmconfirmation = value; }
        }
        protected SWOT_MFG.FrmJoining FrmJoining;
        public SWOT_MFG.FrmJoining FrmJoiningSp
        {
            get { return FrmJoining; }
            set { FrmJoining = value; }
        }

        protected SWOT_MFG.FrmOfferLetter FrmOfferLetter;
        public SWOT_MFG.FrmOfferLetter FrmOfferLetterSp
        {
            get { return FrmOfferLetter; }
            set { FrmOfferLetter = value; }
        }

        protected SWOT_MFG.FrmInterviewProcess FrmInterviewProcess;
        public SWOT_MFG.FrmInterviewProcess FrmInterviewProcessSp
        {
            get { return FrmInterviewProcess; }
            set { FrmInterviewProcess = value; }
        }
        protected SWOT_MFG.FrmCallLetter FrmCallLetter;
        public SWOT_MFG.FrmCallLetter FrmCallLetterSp
        {
            get { return FrmCallLetter; }
            set { FrmCallLetter = value; }
        }
        protected SWOT_MFG.FrmQuestionaries FrmQuestionaries;
        public SWOT_MFG.FrmQuestionaries FrmQuestionariesSp
        {
            get { return FrmQuestionaries; }
            set { FrmQuestionaries = value; }
        }
        protected SWOT_MFG.FrmAssesmentConDetails FrmAssesmentConDetails;
        public SWOT_MFG.FrmAssesmentConDetails FrmAssesmentConDetailsSp
        {
            get { return FrmAssesmentConDetails; }
            set { FrmAssesmentConDetails = value; }
        }
        protected SWOT_MFG.FrmIAssesmentConFactors FrmIAssesmentConFactors;
        public SWOT_MFG.FrmIAssesmentConFactors FrmIAssesmentConFactorsSp
        {
            get { return FrmIAssesmentConFactors; }
            set { FrmIAssesmentConFactors = value; }
        }
        protected SWOT_MFG.FrmIAssesmentFactors FrmIAssesmentFactors;
        public SWOT_MFG.FrmIAssesmentFactors FrmIAssesmentFactorsSp
        {
            get { return FrmIAssesmentFactors; }
            set { FrmIAssesmentFactors = value; }
        }
        protected SWOT_MFG.FrmIAppraisalFactors FrmIAppraisalFactors;
        public SWOT_MFG.FrmIAppraisalFactors FrmIAppraisalFactorsSp
        {
            get { return FrmIAppraisalFactors; }
            set { FrmIAppraisalFactors = value; }
        }
       

        protected SWOT_MFG.FrmExpenseMapping FrmExpenseMapping;
        public SWOT_MFG.FrmExpenseMapping FrmExpenseMappingSp
        {
            get { return FrmExpenseMapping; }
            set { FrmExpenseMapping = value; }
        }
        protected SWOT_MFG.FrmStatisticalProcessCtrl FrmStatisticalProcessCtrl;
        public SWOT_MFG.FrmStatisticalProcessCtrl FrmStatisticalProcessCtrlSp
        {
            get { return FrmStatisticalProcessCtrl; }
            set { FrmStatisticalProcessCtrl = value; }

        }
        protected SWOT_MFG.FrmQualityManual FrmQualityManual;
        public SWOT_MFG.FrmQualityManual FrmQualityManualSp
        {
            get { return FrmQualityManual; }
            set { FrmQualityManual = value; }
        }
        protected SWOT_MFG.FrmPartSubmissionWarranty FrmPartSubmissionWarranty;
        public SWOT_MFG.FrmPartSubmissionWarranty FrmPartSubmissionWarrantySp
        {
            get { return FrmPartSubmissionWarranty; }
            set { FrmPartSubmissionWarranty = value; }
        }
        protected SWOT_MFG.FrmOperationStandard FrmOperationStandard;
        public SWOT_MFG.FrmOperationStandard FrmOperationStandardSp
        {
            get { return FrmOperationStandard; }
            set { FrmOperationStandard = value; }

        }
        protected SWOT_MFG.FrmPPAPCheckList FrmPPAPCheckList;
        public SWOT_MFG.FrmPPAPCheckList FrmPPAPCheckListSp
        {
            get { return FrmPPAPCheckList; }
            set { FrmPPAPCheckList = value; }

        }
        protected SWOT_MFG.FrmCheckingAidsList FrmCheckingAidsList;
        public SWOT_MFG.FrmCheckingAidsList FrmCheckingAidsListSp
        {
            get { return FrmCheckingAidsList; }
            set { FrmCheckingAidsList = value; }

        }
        protected SWOT_MFG.FrmThingsGoneRight FrmThingsGoneRight;
        public SWOT_MFG.FrmThingsGoneRight FrmThingsGoneRightSp
        {
            get { return FrmThingsGoneRight; }
            set { FrmThingsGoneRight = value; }

        }
        protected SWOT_MFG.FrmTimingPlanToolingandGauges FrmTimingPlanToolingandGauges;
        public SWOT_MFG.FrmTimingPlanToolingandGauges FrmTimingPlanToolingandGaugesSp
        {
            get { return FrmTimingPlanToolingandGauges; }
            set { FrmTimingPlanToolingandGauges = value; }
        }
        protected SWOT_MFG.FrmIndustrial FrmIndustrial;
        public SWOT_MFG.FrmIndustrial FrmIndustrialSp
        {
            get { return FrmIndustrial; }
            set { FrmIndustrial = value; }
        }
        protected SWOT_MFG.FrmMouldingSpecification FrmMouldingSpecification;
        public SWOT_MFG.FrmMouldingSpecification FrmMouldingSpecificationSp
        {
            get { return FrmMouldingSpecification; }
            set { FrmMouldingSpecification = value; }
        }
        protected SWOT_MFG.FrmDocumentation FrmDocumentation;
        public SWOT_MFG.FrmDocumentation FrmDocumentationSp
        {
            get { return FrmDocumentation; }
            set { FrmDocumentation = value; }
        }
        protected SWOT_MFG.FrmBudgetProposal BudgetProposal;
        public SWOT_MFG.FrmBudgetProposal BudgetProposalSp
        {
            get { return BudgetProposal; }
            set { BudgetProposal = value; }
        }
        protected SWOT_MFG.FrmQPS FrmQPS;
        public SWOT_MFG.FrmQPS FrmQPSSp
        {
            get { return FrmQPS; }
            set { FrmQPS = value; }
        }

        protected SWOT_MFG.FrmCostcenteVsExpenseMap FrmCostcenteVsExpenseMap;
        public SWOT_MFG.FrmCostcenteVsExpenseMap FrmCostcenteVsExpenseMapsp
        {
            get { return FrmCostcenteVsExpenseMap;}
            set { FrmCostcenteVsExpenseMap = value; }
        }

        protected SWOT_MFG.FrmCustNotSaleItemMap FrmCustNotSaleItemMap;
        public SWOT_MFG.FrmCustNotSaleItemMap FrmCustNotSaleItemMapSp
        {
            get { return FrmCustNotSaleItemMap; }
            set { FrmCustNotSaleItemMap = value; }
        }

        protected SWOT_MFG.FrmToolBomReport FrmToolBomReport;
        public SWOT_MFG.FrmToolBomReport FrmToolBomReportsp
        {
            get { return FrmToolBomReport; }
            set { FrmToolBomReport = value; }
        }

        protected SWOT_MFG.FrmOEEReportRams FrmOEEReportRams;
        public SWOT_MFG.FrmOEEReportRams FrmOEEReportRamssp
        {
            get { return FrmOEEReportRams; }
            set { FrmOEEReportRams = value; }
        }

        protected SWOT_MFG.FrmTentativeSchRpt FrmTentativeSchRpt;
        public SWOT_MFG.FrmTentativeSchRpt FrmTentativeSchRptSp
        {
            get { return FrmTentativeSchRpt; }
            set { FrmTentativeSchRpt = value; }
        }

        protected SWOT_MFG.FrmReqForQuot FrmReqForQuot;
        public SWOT_MFG.FrmReqForQuot FrmReqForQuotSp
        {
            get { return FrmReqForQuot; }
            set { FrmReqForQuot = value; }
        }

   
             protected SWOT_MFG.  Frmquotation Frmquotation;
        public SWOT_MFG.  Frmquotation FrmquotationSp
        {
            get { return Frmquotation; }
            set { Frmquotation = value; }   
        }


        protected SWOT_MFG.FrmRFQReport FrmRFQReport;
        public SWOT_MFG.FrmRFQReport FrmRFQReportSp
        {
            get { return FrmRFQReport; }
            set { FrmRFQReport = value; }
        }

        protected SWOT_MFG.FrmEnquiry FrmEnquiry;
        public SWOT_MFG.FrmEnquiry  FrmEnquirySp
        {
            get { return FrmEnquiry; }
            set { FrmEnquiry = value; }
        }

        protected SWOT_MFG.FrmPlanSummaryReport FrmPlanSummaryReport;
        public SWOT_MFG.FrmPlanSummaryReport  FrmPlanSummaryReportSp
        {
            get { return FrmPlanSummaryReport; }
            set { FrmPlanSummaryReport = value; }
        }
        protected SWOT_MFG.FrmPDISummaryReport FrmPDISummaryReport;
        public SWOT_MFG.FrmPDISummaryReport FrmPDISummaryReportSp
        {
            get { return FrmPDISummaryReport; }
            set { FrmPDISummaryReport = value; }
        }
        protected SWOT_MFG.FrmDespatchFailureReport FrmDespatchFailureReport;
        public SWOT_MFG.FrmDespatchFailureReport FrmDespatchFailureReportSp
        {
            get { return FrmDespatchFailureReport; }
            set { FrmDespatchFailureReport = value; }
        }
        protected SWOT_MFG.FrmScheduleSummaryReport FrmScheduleSummaryReport;
        public SWOT_MFG.FrmScheduleSummaryReport FrmScheduleSummaryReportSp
        {
            get { return FrmScheduleSummaryReport; }
            set { FrmScheduleSummaryReport = value; }
        }
        protected SWOT_MFG.FrmProductionEntryidealHouresReport FrmProductionEntryidealHouresReport;
        public SWOT_MFG.FrmProductionEntryidealHouresReport FrmProductionEntryidealHouresReportSp
        {
            get { return FrmProductionEntryidealHouresReport; }
            set { FrmProductionEntryidealHouresReport = value; }
        }

        protected SWOT_MFG.FrmInhousePpmRpt FrmInhousePpmRpt;
        public SWOT_MFG.FrmInhousePpmRpt FrmInhousePpmRptSp
        {
            get { return FrmInhousePpmRpt; }
            set { FrmInhousePpmRpt = value; }
        }




        protected SWOT_MFG.FrmRejectionNewAnalysis FrmRejectionNewAnalysis;
        public SWOT_MFG.FrmRejectionNewAnalysis FrmRejectionNewAnalysisSp
        {
            get { return FrmRejectionNewAnalysis; }
            set { FrmRejectionNewAnalysis = value; }
        }

        protected SWOT_MFG.FrmCustomerVsDocument FrmCustomerVsDocument;
        public SWOT_MFG.FrmCustomerVsDocument FrmCustomerVsDocumentSp
        {
            get { return FrmCustomerVsDocument; }
            set { FrmCustomerVsDocument = value; }
        }
        protected SWOT_MFG.FrmDespatchPlanUpload FrmDespatchPlanUpload;
        public SWOT_MFG.FrmDespatchPlanUpload FrmDespatchPlanUploadSp
        {
            get { return FrmDespatchPlanUpload; }
            set { FrmDespatchPlanUpload = value; }
        }

        protected SWOT_MFG.FrmDocument FrmDocument;
        public SWOT_MFG.FrmDocument FrmDocumentSp
        {
            get { return FrmDocument; }
            set { FrmDocument = value; }
        }
        protected SWOT_MFG.MaterialCategoryMaster MaterialCategoryMaster;
        public SWOT_MFG.MaterialCategoryMaster MaterialCategoryMasterSP
        {
            get { return MaterialCategoryMaster; }
            set { MaterialCategoryMaster = value; }
        }
        protected SWOT_MFG.FrmMaterial_Consuption FrmMaterial_Consuption;
        public SWOT_MFG.FrmMaterial_Consuption FrmMaterial_ConsuptionSp
        {
            get { return FrmMaterial_Consuption; }
            set { FrmMaterial_Consuption = value; }
        }


    }
}
