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
    public partial class FrmView : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public static string listvar;
        public static string ListSubVar;
        public static string ListSubVar1;
        public static string ListSubVar2;
        public static string ListSubVar3;
        public static string ListSubVar4;
        public static string ListSubVar5;
        public static bool AscFlag;
        public static string strField1;
        public static string strField2;
        public static string strHeaderName;
        public static string strHeaderCode;
        public static string strOrdSQL;
        public static bool selFlag;
        public static string FlagName;

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        SWOT_MFG.CLSFrm FrmCLS = new SWOT_MFG.CLSFrm();

        //private const int WM_NCLBUTTONDBLCLK = 0xA3;
        //const int WM_SYSCOMMAND = 0x0112;
        //const int SC_MOVE = 0xF010;
        //private int WM_QUERYENDSESSION = 0x11;

        //protected override void WndProc(ref Message m)
        //{
        //    if (m.Msg == WM_NCLBUTTONDBLCLK)
        //    {
        //        m.Result = IntPtr.Zero;
        //        return;
        //    }
        //    else if (m.Msg == WM_SYSCOMMAND)
        //    {
        //        int command = m.WParam.ToInt32() & 0xfff0;
        //        if (command == SC_MOVE)
        //            return;
        //    }
        //    else if (m.Msg.Equals(WM_QUERYENDSESSION))
        //    {
        //        con = SW.SwotConnection();
        //        con.Open();
        //        cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
        //        TheReader = cmd.ExecuteReader();
        //        TheReader.Close();
        //        con.Close();
        //        Environment.Exit(0);
        //    }
        //    base.WndProc(ref m);
        //}

        #region Form View
        public
            FrmView(Form Frm, string ScName)
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            //TxtSearch.Text = MdlAuto.StrSearchText;

            FlagName = ScName;

            if (ScName == "REPORT")
            {
                FrmCLS.FrmReportSp = (SWOT_MFG.FrmReport)Frm;
            }
            else if (ScName == "ShearingPlan")
            {
                FrmCLS.ShearingPlanSP= (SWOT_MFG.ShearingPlan)Frm;
            }
            else if (ScName == "IAFTDocuments")
            {
                FrmCLS.IAFTDocumentsSP = (SWOT_MFG.IAFTDocuments)Frm;
            }
            else if (ScName == "PendingProductionEntry")
            {
                FrmCLS.PendingProductionEntrySp = (SWOT_MFG.PendingProductionEntry)Frm;
            }
            else if (ScName == "UnitCode")
            {
                FrmCLS.UnitVsPartMappingSP = (SWOT_MFG.UnitVsPartMapping)Frm;
            }
            else if (ScName == "MaterialRequirementsPlanning")
            {
                FrmCLS.MaterialRequirementsPlanningSP = (SWOT_MFG.MaterialRequirementsPlanning)Frm;
            }
            else if (ScName == "MatMap")
            {
                FrmCLS.MaterialMappingSP = (SWOT_MFG.MaterialMapping)Frm;
            }
            else if (ScName == "FrmPlanVsActualReport")
            {
                FrmCLS.FrmPlanVsActualReportSP = (SWOT_MFG.FrmPlanVsActualReport)Frm;
            }
            else if (ScName == "FrmSalesReturnReport")
            {
                FrmCLS.FrmSalesReturnReportSP = (SWOT_MFG.FrmSalesReturnReport)Frm;
            }
            else if (ScName == "FrmQualityratingforVendorRams")
            {
                FrmCLS.FrmQualityratingforVendorRamsSP = (SWOT_MFG.FrmQualityratingforVendorRams)Frm;
            }
            else if (ScName == "FrmSubContractorScheduleVsGrnDetails")
            {
                FrmCLS.FrmSubContractorScheduleVsGrnDetailsSP = (SWOT_MFG.FrmSubContractorScheduleVsGrnDetails)Frm;
            }
            else if (ScName == "Eway")
            {
                FrmCLS.EwaySP = (SWOT_MFG.Eway)Frm;
            }
            else if (ScName == "FoodDeductionRpt")
            {
                FrmCLS.FoodDeductionRptSP = (SWOT_MFG.FoodDeductionRpt)Frm;
            }

            else if (ScName == "FoodDeduction")
            {
                FrmCLS.FoodDeductionSP = (SWOT_MFG.FoodDeduction)Frm;
            }

            else if (ScName == "BatchCreation_Flow_Process")
            {
                FrmCLS.BatchCreation_Flow_Processsp = (SWOT_MFG.BatchCreation_Flow_Process)Frm;
            }

            else if (ScName == "Batch_Creation")
            {
                FrmCLS.Batch_CreationSP = (SWOT_MFG.Batch_Creation)Frm;
            }
            else if (ScName == "MaterialCost")
            {
                FrmCLS.FrmMaterialCostSP = (SWOT_MFG.FrmMaterialCost)Frm;
            }
            else if (ScName == "DirectGateInward")
            {
                FrmCLS.DirectGateInwardSp = (SWOT_MFG.DirectGateInward)Frm;
            }
            else if (ScName == "GateInwardStatusRpt")
            {
                FrmCLS.GateInwardStatusRptSp = (SWOT_MFG.GateInwardStatusRpt)Frm;
            }
            else if (ScName == "ModelMaster")
            {
                FrmCLS.frmModelSP = (SWOT_MFG.frmModel)Frm;
            }
            else if (ScName == "MachineCost")
            {
                FrmCLS.FrmMachineCostSp = (SWOT_MFG.FrmMachineCost)Frm;
            }

            else if (ScName == "CostEsti")
            {
                FrmCLS.FrmCostEstimationNewsp = (SWOT_MFG.FrmCostEstimationNew)Frm;
            }
           
            else if (ScName == "QPS")
            {
                FrmCLS.FrmQPSSp = (SWOT_MFG.FrmQPS)Frm;
            }
            else if (ScName == "PurIndentVsPoReport")
            {
                FrmCLS.FrmPurIndentVsPoReportSp = (SWOT_MFG.FrmPurIndentVsPoReport)Frm;
            }
            else if (ScName == "MouldSpecification")
            {
                FrmCLS.FrmMouldingSpecificationSp = (SWOT_MFG.FrmMouldingSpecification)Frm;
            }
            else if (ScName == "FrmQuotationReport")
            {
                FrmCLS.FrmQuotationReportsp = (SWOT_MFG.FrmQuotationReport)Frm;
            }
            else if (ScName == "Documentation")
            {
                FrmCLS.FrmDocumentationSp = (SWOT_MFG.FrmDocumentation)Frm;
            }
            else if (ScName == "ProductQuality")
            {
                FrmCLS.FrmProductQualitySp = (SWOT_MFG.FrmProductQuality)Frm;
            }
            else if (ScName == "TimingPlanTool")
            {
                FrmCLS.FrmTimingPlanToolingandGaugesSp = (SWOT_MFG.FrmTimingPlanToolingandGauges)Frm;
            }
            else if (ScName == "QualityManual")
            {
                FrmCLS.FrmQualityManualSp = (SWOT_MFG.FrmQualityManual)Frm;
            }
            else if (ScName == "Industrial")
            {
                FrmCLS.FrmIndustrialSp = (SWOT_MFG.FrmIndustrial)Frm;
            }
            //else if (ScName == "BudgetLedgerChange")
            //{
            //    FrmCLS.FrmBudgetLedgerChangeSp = (SWOT_MFG.FrmBudgetLedgerChange)Frm;
            //}
            else if (ScName == "FinalProductIssueReport")
            {
                FrmCLS.FinalProductIssueReportsp = (SWOT_MFG.FinalProductIssueReport)Frm;
            }
            else if (ScName == "FrmFinalProductReqestionReport")
            {
                FrmCLS.FrmFinalProductReqestionReportsp = (SWOT_MFG.FrmFinalProductReqestionReport)Frm;
            }
            else if (ScName == "QualityControl")
            {
                FrmCLS.FrmQualityControlSp = (SWOT_MFG.FrmQualityControl)Frm;
            }
            else if (ScName == "PPAPCheck")
            {
                FrmCLS.FrmPPAPCheckListSp = (SWOT_MFG.FrmPPAPCheckList)Frm;
            }
            else if (ScName == "Documentation")
            {
                FrmCLS.FrmDocumentationSp = (SWOT_MFG.FrmDocumentation)Frm;
            }
            else if (ScName == "FrmMachineWorkingHours")
            {
                FrmCLS.FrmMachineWorkingHourssp = (SWOT_MFG.FrmMachineWorkingHours)Frm;
            }
            else if (ScName == "CheckingList")
            {
                FrmCLS.FrmCheckingAidsListSp = (SWOT_MFG.FrmCheckingAidsList)Frm;
            }
            else if (ScName == "FrmRMStock")
            {
                FrmCLS.FrmRMStocksp = (SWOT_MFG.FrmRMStock)Frm;
            }
            else if (ScName == "PartSubWarranty")
            {
                FrmCLS.FrmPartSubmissionWarrantySp = (SWOT_MFG.FrmPartSubmissionWarranty)Frm;
            }
            else if (ScName == "ThingsDone")
            {
                FrmCLS.FrmThingsGoneRightSp = (SWOT_MFG.FrmThingsGoneRight)Frm;
            }
            else if (ScName == "FrmWorkInProcessStock")
            {
                FrmCLS.FrmWorkInProcessStocksp = (SWOT_MFG.FrmWorkInProcessStock)Frm;
            }
            else if (ScName == "ReworkMaterialRequest")
            {
                FrmCLS.FrmReworkMaterialRequestSP = (SWOT_MFG.FrmReworkMaterialRequest)Frm;
            }
            else if (ScName == "FrmBudgetReport")
            {
                FrmCLS.FrmBudgetReportsp = (SWOT_MFG.FrmBudgetReport)Frm;
            }
            else if (ScName == "PayJVmapping")
            {
                FrmCLS.FrmPayrollJvMappingSp = (SWOT_MFG.FrmPayrollJvMapping)Frm;
            }
            else if (ScName == "ODRequestEmp")
            {
                FrmCLS.FrmODRequestEmpSp = (SWOT_MFG.FrmODRequestEmp)Frm;
            }
            else if (ScName == "CatMaster")
            {
                FrmCLS.FrmCatMasterSp = (SWOT_MFG.FrmCatMaster)Frm;
            }
            else if (ScName == "ReqForQuot")
            {
                FrmCLS.FrmReqForQuotSp = (SWOT_MFG.FrmReqForQuot)Frm;
            }
            else if (ScName == "NestingCal")
            {
                FrmCLS.NestingTransSp = (SWOT_MFG.NestingTrans)Frm;
            }
            else if (ScName == "FrmEnquiryReport")
            {
                FrmCLS.FrmEnquiryReportsp = (SWOT_MFG.FrmEnquiryReport)Frm;
            }
            else if (ScName == "FrmOEEReportNew")
            {
                FrmCLS.FrmOEEReportNewsp = (SWOT_MFG.FrmOEEReportNew)Frm;
            }
            else if (ScName == "FrmOEEReportNewRam")
            {
                FrmCLS.FrmOEEReportRamssp = (SWOT_MFG.FrmOEEReportRams)Frm;
            }
            else if (ScName == "FrmOutstandingBills")
            {
                FrmCLS.FrmOutstandingBillssp = (SWOT_MFG.FrmOutstandingBills)Frm;
            }
            else if (ScName == "ItemMasterTemplateReport")
            {
                FrmCLS.ItemMasterTemplateReportSp = (SWOT_MFG.ItemMasterTempReport)Frm;
            }
            else if (ScName == "FrmNonAccountsPurchaseBillApproval")
            {
                FrmCLS.FrmNonAccountsPurchaseBillApprovalsp = (SWOT_MFG.FrmNonAccountsPurchaseBillApproval)Frm;
            }
            else if (ScName == "ApprovedSetup")
            {
                FrmCLS.FrmApprodsp = (SWOT_MFG.FrmApprodSetup)Frm;
            }
            else if (ScName == "ApprovedvalueSetup")
            {
                FrmCLS.FrmAppValueWiseSp = (SWOT_MFG.FrmAppValueWise)Frm;
            }
          
            else if (ScName == "ItemDrawingReport")
            {
                FrmCLS.FrmItemDrawingReportsp = (SWOT_MFG.FrmItemDrawingReport)Frm;
            }
            else if (ScName == "FrmProductionMachineVsSummary")
            {
                FrmCLS.FrmProductionMachineVsSummarysp = (SWOT_MFG.FrmProductionMachineVsSummary)Frm;
            }

            else if (ScName == "VendorRating")
            {
                FrmCLS.FrmVendorRatingSp = (SWOT_MFG.FrmVendorRating)Frm;
            }
            else if (ScName == "FrmPurchaseBillApproval")
            {
                FrmCLS.FrmPurchaseBillApprovalsp = (SWOT_MFG.FrmPurchaseBillApproval)Frm;
            }
            else if (ScName == "FrmNPDFeasibility")
            {
                FrmCLS.FrmNPDFeasibilitysp = (SWOT_MFG.FrmNPDFeasibility)Frm;
            }
            else if (ScName == "BellowsReport")
            {
                FrmCLS.FrmBellowsReportsp = (SWOT_MFG.FrmBellowsReport)Frm;
            }
            else if (ScName == "DesignReg")
            {
                FrmCLS.FrmDesignRegistersp = (SWOT_MFG.FrmDesignRegister)Frm;
            }
            else if (ScName == "ProductionRejection")
            {
                FrmCLS.FrmProductionProcessSp = (SWOT_MFG.FrmProductionProcess)Frm;
            }
            else if (ScName == "CertificationList")
            {
                FrmCLS.CertificationListSp = (SWOT_MFG.CertificationList)Frm;
            }
            else if (ScName == "operationwisedetails")
            {
                FrmCLS.FrmOperationWiseItemDetailsSp = (SWOT_MFG.FrmOperationWiseItemDetails)Frm;
            }
            else if (ScName == "ReworkMaterialIssue")
            {
                FrmCLS.FrmReworkMatIssuesp = (SWOT_MFG.FrmReworkMatIssue)Frm;
            }
            else if (ScName == "PackingList")
            {
                FrmCLS.FrmPackingListNewSP = (SWOT_MFG.FrmPackingListNew)Frm;
            }
            else if (ScName == "RmConversionDB")
            {
                FrmCLS.FrmShearingProdEntryDBSp = (SWOT_MFG.FrmShearingProdEntryDB)Frm;
            }
            else if (ScName == "MachineMapping")
            {
                FrmCLS.FrmMachineMappingsp = (SWOT_MFG.FrmMachineMapping)Frm;
            }
            else if (ScName == "InvoiceSetting")
            {
                FrmCLS.InvoiceSettingScreensp = (SWOT_MFG.InvoiceSettingScreen)Frm;
            }
            else if (ScName == "CustomerGrnVsDc")
            {
                FrmCLS.FrmCustomerGrnVsDcReportsp = (SWOT_MFG.FrmCustomerGrnVsDcReport)Frm;
            }





            else if (ScName == "Material_Consuption")
            {
                FrmCLS.FrmMaterial_ConsuptionSp = (SWOT_MFG.FrmMaterial_Consuption)Frm;
            }


            else if (ScName == "TurnOverCostingReport")
            {
                FrmCLS.InvoiceCostingReportSP = (SWOT_MFG.InvoiceCostingReport)Frm;
            }
            else if (ScName == "StockValueRpt")
            {
                FrmCLS.FrmStockValueReportNSP = (SWOT_MFG.FrmStockValueReportN)Frm;
            }
            else if (ScName == "FinishedGoodCategory")
            {
                FrmCLS.FinishedGoodCategorysp = (SWOT_MFG.FinishedGoodCategory)Frm;
            }
            else if (ScName == "FrmMachineWiseProduction")
            {
                FrmCLS.FrmMachineWiseProductionEntSp = (SWOT_MFG.FrmMachineWiseProductionEnt)Frm;
            }
            else if (ScName == "Feasibility")
            {
                FrmCLS.FrmFeasibilityRegisterSp = (SWOT_MFG.FrmFeasibilityRegister)Frm;
            }
            else if (ScName == "MeterReadingRpt")
            {
                FrmCLS.FrmMeterReadingReportSp = (SWOT_MFG.FrmMeterReadingReport)Frm;
            }
            else if (ScName == "FeasibilityReviewRep")
            {
                FrmCLS.FrmFeasibilityReviewRepSp = (SWOT_MFG.FrmFeasibilityReviewRep)Frm;
            }
            else if (ScName == "MTTR")
            {
                FrmCLS.FrmMTTRMTBRTargetSp = (SWOT_MFG.FrmProductionTarget)Frm;
            }
            //else if (ScName == "NPDPartMasterNew")
            //{
            //    FrmCLS.FrmNPDPartMasterSp = (SWOT_MFG.FrmNPDPartMaster)Frm;
            //}
            else if (ScName == "BankStockvalue")
            {
                FrmCLS.FrmBankStockStatement1sp = (SWOT_MFG.FrmBankStockStatement1)Frm;
            }

            else if (ScName == "ItemSpecNew")
            {
                FrmCLS.ItemSpecSp = (SWOT_MFG.ItemSpec)Frm;
            }

            else if (ScName == "ScheduleVsGrnRep")
            {
                FrmCLS.FrmScheduleVsGRNPendDetailsSp = (SWOT_MFG.FrmSupplierScheduleVsGRNPendDetails)Frm;
            }
            else if (ScName == "NonCustomerReceivable")
            {
                FrmCLS.FrmNonCustomerReceivablesp = (SWOT_MFG.FrmNonCustomerReceivable)Frm;
            }
            else if (ScName == "TermsCondition")
            {
                FrmCLS.FrmTermsConditionSp = (SWOT_MFG.FrmTermsCondition)Frm;
            }
            else if (ScName == "BreakDownRpt")
            {
                FrmCLS.FrmBreakDownReportSp = (SWOT_MFG.FrmBreakDownReport)Frm;
            }

            else if (ScName == "QualityRatingRpt")
            {
                FrmCLS.FrmQualityRatingReportsp = (SWOT_MFG.FrmQualityRatingReport)Frm;
            }
            else if (ScName == "SCScheduleVsDCRep")
            {
                FrmCLS.FrmScheduleVsDCDetailssp = (SWOT_MFG.FrmSubContractorScheduleVsDCDetails)Frm;
            }


            else if (ScName == "SCDcWithoutJobcard")
            {
                FrmCLS.FrmSubDcWithoutJobcardSp = (SWOT_MFG.FrmSubDcWithoutJobcard)Frm;
            }
            else if (ScName == "PoVsGrnAgeing")
            {
                FrmCLS.FrmPoVsGRNAgeingsp = (SWOT_MFG.FrmPoVsGRNAgeing)Frm;
            }
            else if (ScName == "DisAssemblyEntry")
            {
                FrmCLS.FrmDisAssemblyEntrySP = (SWOT_MFG.FrmDisAssemblyEntry)Frm;
            }
            else if (ScName == "Material Planning")
            {
                FrmCLS.FrmMaterialPlanningSp = (SWOT_MFG.FrmMaterialPlanning)Frm;
            }
            else if (ScName == "ScheduleSummaryRep")
            {
                FrmCLS.FrmVendorScheduleSummaryRepsp = (SWOT_MFG.FrmVendorScheduleSummaryRep)Frm;
            }

            else if (ScName == "DefectAnalysis")
            {
                FrmCLS.FrmDefectAnalysissp = (SWOT_MFG.FrmDefectAnalysis)Frm;
            }
            else if (ScName == "NonSupplierPayable")
            {
                FrmCLS.FrmNonSupplierPayablesp = (SWOT_MFG.FrmNonSupplierPayable)Frm;
            }
            else if (ScName == "BillType")
            {
                FrmCLS.FrmBillTypesp = (SWOT_MFG.FrmBillType)Frm;
            }
            else if (ScName == "GSTOnlineReturnsPurchase")
            {
                FrmCLS.FrmGSTPurchaseOnlineReturnsSp = (SWOT_MFG.FrmGSTPurchaseOnlineReturns)Frm;
            }
            else if (ScName == "NonAccountsPurchaseBillGST")
            {
                FrmCLS.FrmNonAccountsPurchesBillEntryGSTsp = (SWOT_MFG.FrmNonAccountsPurchesBillEntryGST)Frm;
            }

            else if (ScName == "PurchaseBillCapitalGST")
            {
                FrmCLS.FrmPurchesBillEntryCapGSTSp = (SWOT_MFG.FrmPurchesBillEntryCapGST)Frm;
            }
            else if (ScName == "GeneralMaterialVsRequestIssue")
            {
                FrmCLS.FrmGeneralMaterialVsIssuesp = (SWOT_MFG.FrmGeneralMaterialVsIssue)Frm;
            }
            else if (ScName == "ItemWiseOpening")
            {
                FrmCLS.FrmItemWiseOpeningReportsp = (SWOT_MFG.FrmItemWiseOpeningReport)Frm;
            }
            else if (ScName == "SalesMIS")
            {
                FrmCLS.FrmSalesMISRptSp = (SWOT_MFG.FrmSalesMISRpt)Frm;
            }
            else if (ScName == "DayWiseInsp")
            {
                FrmCLS.FrmDayWiseInspectionSp = (SWOT_MFG.FrmDayWiseInspection)Frm;
            }
            else if (ScName == "JCItemWise")
            {
                FrmCLS.FrmJobCardItemWiseSp = (SWOT_MFG.FrmJobCardItemWise)Frm;
            }
            else if (ScName == "JCItemWiseSum")
            {
                FrmCLS.FrmJobCardItemSummarySp = (SWOT_MFG.FrmJobCardItemSummary)Frm;
            }

            else if (ScName == "GeneralMaterialRequest")
            {
                FrmCLS.FrmGeneralMaterialReqsp = (SWOT_MFG.FrmGeneralMaterialReq)Frm;
            }

            else if (ScName == "NonAccCreditNote")
            {
                FrmCLS.FrmNonAccCreditNotesp = (SWOT_MFG.FrmNonAccCreditNote)Frm;
            }

            else if (ScName == "NonAccDebitNote")
            {
                FrmCLS.FrmNonAccontsDebitNotesp = (SWOT_MFG.FrmNonAccontsDebitNote)Frm;
            }
            else if (ScName == "GeneralMaterialIssue")
            {
                FrmCLS.FrmGeneralMaterialIssuesp = (SWOT_MFG.FrmGeneralMaterialIssue)Frm;
            }
            else if (ScName == "GSTOnlineReturns")
            {
                FrmCLS.FrmGSTOnlineReturnsSP = (SWOT_MFG.FrmGSTOnlineReturns)Frm;
            }
            else if (ScName == "AdjusterDetails")
            {
                FrmCLS.FrmAdjusterDetailssp = (SWOT_MFG.FrmAdjusterDetails)Frm;
            }
            else if (ScName == "ArrearPcsRpt")
            {
                FrmCLS.ArrearPcsRptSp = (SWOT_MFG.ArrearProcessRpt)Frm;
            }
            else if (ScName == "InvoiceAutoRpt")
            {
                FrmCLS.InvoiceAutoGenRptsp = (SWOT_MFG.InvoiceAutoGenRpt)Frm;
            }
            else if (ScName == "OperationOrderMaster")
            {
                FrmCLS.FrmOperationOrderMasterSp = (SWOT_MFG.FrmOperationOrderMaster)Frm;
            }
            else if (ScName == "CustReceiptRpt")
            {
                FrmCLS.CustReceiptRptsp = (SWOT_MFG.CustReceiptRpt)Frm;
            }
            else if (ScName == "APQP")
            {
                FrmCLS.FrmMaterialDiscrepancyAdviceSp = (SWOT_MFG.FrmMaterialDiscrepancyAdvice)Frm;
            }
            else if (ScName == "SCGrnWithoutJobcard")
            {
                FrmCLS.FrmSCGrnWithoutJobcardSp = (SWOT_MFG.FrmSCGrnWithoutJobcard)Frm;
            }

            else if (ScName == "PurchaseRevRpt")
            {
                FrmCLS.FrmPurchaseRevRptSp = (SWOT_MFG.FrmPurchaseRevRpt)Frm;
            }
            else if (ScName == "LoanCal")
            {
                FrmCLS.LoanCalculationSp = (SWOT_MFG.FrmLoanCalculation)Frm;
            }
            else if (ScName == "SalesInvoiceRpt")
            {
                FrmCLS.SalesInvoiceReportsp = (SWOT_MFG.SalesInvoiceReport)Frm;
            }
            else if (ScName == "SalaryComparisionReport")
            {
                FrmCLS.FrmSalaryComparisionReportSp = (SWOT_MFG.FrmSalaryComparisionReport)Frm;
            }
            else if (ScName == "PurchaseBillEntryReport")
            {
                FrmCLS.FrmPurchaseBillEntryReportSp = (SWOT_MFG.FrmPurchaseBillEntryReport)Frm;
            }
            else if (ScName == "FgCoverage")
            {
                FrmCLS.frmFgCoveragesp = (SWOT_MFG.frmFgCoverage)Frm;
            }
            else if (ScName == "KanbanClose")
            {
                FrmCLS.KanbanCloseSp = (SWOT_MFG.FrmKanbanClose)Frm;
            }
            else if (ScName == "ProductionEntry")
            {
                FrmCLS.FrmProductionEntryRptsp = (SWOT_MFG.FrmProductionEntryRpt)Frm;
            }
            else if (ScName == "PrdEntryZig")
            {
                FrmCLS.FrmProductionEntrysp = (SWOT_MFG.FrmProductionEntry)Frm;
            }
            else if (ScName == "SalProRpt")
            {
                FrmCLS.FrmPayElementMappingRptSP = (SWOT_MFG.FrmPayElementMappingRpt)Frm;
            }
            else if (ScName == "SalProRpt1")
            {
                FrmCLS.SalaryProcessRptSp = (SWOT_MFG.SalaryProcessRpt)Frm;
            }
            else if (ScName == "LeaveEnhancement")
            {
                FrmCLS.FrmLeaveEnhancementSp = (SWOT_MFG.FrmLeaveEnhancement)Frm;
            }
            else if (ScName == "workcenterstock")
            {
                FrmCLS.StockworkcenterSp = (SWOT_MFG.FrmStockTransfer)Frm;
            }
            else if (ScName == "ProductRpt")
            {
                FrmCLS.ProductTypeSCReportsp = (SWOT_MFG.ProductTypeSCReport)Frm;
            }
            else if (ScName == "SalProCumRpt")
            {
                FrmCLS.SalaryProcessCumRptSp = (SWOT_MFG.SalaryProcessCumRpt)Frm;
            }

            else if (ScName == "PreDispatchInspection")
            {
                FrmCLS.FrmPreDispatchInspectionSp = (SWOT_MFG.FrmPreDispatchInspection)Frm;
            }
            //else if (ScName == "MachineCard")
            //{
            //    FrmCLS.FrmMachineHistroyCardSp = (SWOT_MFG.FrmMachineHistroyCard)Frm;
            //}

            else if (ScName == "InvoiceAsnRpt")
            {
                FrmCLS.InvoiceAsnUploadsp = (SWOT_MFG.InvoiceAsnUpload)Frm;
            }
            else if (ScName == "CapacityPlan")
            {
                FrmCLS.FrmMachineCapacityPlanSp = (SWOT_MFG.FrmMachineCapacityPlan)Frm;
            }
            else if (ScName == "MachineLoadAnalysis")
            {
                FrmCLS.FrmMachineLoadAnalysisSp = (SWOT_MFG.FrmMachineLoadAnalysis)Frm;
            }
            else if (ScName == "ProductionPlan")
            {
                FrmCLS.FrmProductionPlanSp = (SWOT_MFG.FrmProductionPlan)Frm;
            }
            else if (ScName == "PartVsMachineMapp")
            {
                FrmCLS.FrmPartVsMachineMappingSp = (SWOT_MFG.FrmPartVsMachineMapping)Frm;
            }
            else if (ScName == "GrnWiseStock")
            {
                FrmCLS.FrmGrnWiseStockNewsp = (SWOT_MFG.FrmGrnWiseStockNew)Frm;
            }
            else if (ScName == "TDSREPORT")
            {
                FrmCLS.frmTDSRptSp = (SWOT_MFG.frmTDSRpt)Frm;
            }
            else if (ScName == "PartConversion")
            {
                FrmCLS.FrmPartConversionSp = (SWOT_MFG.FrmPartConversion)Frm;
            }
            else if (ScName == "NPDPrdEntry")
            {
                FrmCLS.FrmNPDPrdEntsp = (SWOT_MFG.FrmNPDPrdEnt)Frm;
            }

            else if (ScName == "SalesSummary")
            {
                FrmCLS.FrmSalesSummaryReportSp = (SWOT_MFG.FrmSalesSummaryReport)Frm;
            }
            else if (ScName == "SalesSummaryy")
            {
                FrmCLS.FrmSalesSummarySp = (SWOT_MFG.FrmSalesSummary)Frm;
            }
            else if (ScName == "InvoiceTopPart")
            {
                FrmCLS.FrmInvoiceTopPartSp = (SWOT_MFG.FrmInvoiceTopPart)Frm;
            }
            else if (ScName == "InvoiceItem")
            {
                FrmCLS.FrmInvoiceItemGraphSp = (SWOT_MFG.FrmInvoiceItemGraph)Frm;
            }
            else if (ScName == "GRNTopPart")
            {
                FrmCLS.FrmGRNTopPartSP = (SWOT_MFG.FrmGRNTopPart)Frm;
            }
            else if (ScName == "InvoiceTopCust")
            {
                FrmCLS.FrmInvoiceTopCustomerSp = (SWOT_MFG.FrmInvoiceTopCustomer)Frm;
            }
            else if (ScName == "InvoiceBillSystemRpt")
            {
                FrmCLS.InvoiceBillSystemReportsp = (SWOT_MFG.InvoiceBillSystemReport)Frm;
            }
            else if (ScName == "ServicePoGST")
            {
                FrmCLS.FrmServicePoGSTsp = (SWOT_MFG.FrmServicePoGST)Frm;
            }
            else if (ScName == "ToolCard")
            {
                FrmCLS.FrmToolHistroyCardSp = (SWOT_MFG.FrmToolHistroyCard)Frm;
            }
            else if (ScName == "MaintenanceScheduleConfirmationReport")
            {
                FrmCLS.FrmMaintenanceScheduleConfirmationReportSp = (SWOT_MFG.FrmMaintenanceScheduleConfirmationReport)Frm;
            }
            else if (ScName == "ElectricalParameterType")
            {
                FrmCLS.ElectricalParameterTypesp = (SWOT_MFG.FrmElectricalParameterType)Frm;
            }
            else if (ScName == "ElectricItemCategory")
            {
                FrmCLS.ElectricItemCategorysp = (SWOT_MFG.FrmElectricItemCategory)Frm;
            }
            else if (ScName == "ElectricalItemsData")
            {
                FrmCLS.ElectricalItemsDatasp = (SWOT_MFG.FrmElectricalItemsData)Frm;
            }
            else if (ScName == "SCPoAmdGST")
            {
                FrmCLS.FrmSCPOAmdGSTSp = (SWOT_MFG.FrmSCPOAmdGST)Frm;
            }
            else if (ScName == "PurchaseSummaryRpt")
            {
                FrmCLS.FrmPurchaseSummaryReportSp = (SWOT_MFG.FrmPurchaseSummaryReport)Frm;
            }
            else if (ScName == "MacBrkReqTool")
            {
                FrmCLS.FrmMacBrkReqToolsp = (SWOT_MFG.FrmMacBrkReqTool)Frm;
            }
            else if (ScName == "GenMatReturn")
            {
                FrmCLS.FrmGeneralMatReturnsp = (SWOT_MFG.FrmGeneralMatReturn)Frm;
            }
            else if (ScName == "MacBrkMainTool")
            {
                FrmCLS.FrmMacBrkDownMainToolsp = (SWOT_MFG.FrmMacBrkDownMainTool)Frm;
            }
            else if (ScName == "StockTransferInspection")
            {
                FrmCLS.FrmStockTransferInspSp = (SWOT_MFG.FrmStockTransferInsp)Frm;
            }
            else if (ScName == "PurchaseRpt")
            {
                FrmCLS.PurchaseRegisterSp = (SWOT_MFG.PurchaseRegister)Frm;
            }
            else if (ScName == "InvoiceJobTrack")
            {
                FrmCLS.FrmInvoiceJobcardtrackRptSp = (SWOT_MFG.FrmInvoiceJobcardtrackRpt)Frm;
            }
            else if (ScName == "BillTally")
            {
                FrmCLS.PurchaseBillTallysp = (SWOT_MFG.PurchaseBillTally)Frm;
            }


            else if (ScName == "InvoiceEwayBill")
            {
                FrmCLS.frmAutoEWBSP = (SWOT_MFG.frmAutoEWB)Frm;
            }


            else if (ScName == "ScrapRecon")
            {
                FrmCLS.FrmScrapStkReConcilationSp = (SWOT_MFG.FrmScrapStkReConcilation)Frm;
            }

            else if (ScName == "ProductionSummary")
            {
                FrmCLS.FrmProductionSummaryRptSp = (SWOT_MFG.FrmProductionSummaryRpt)Frm;
            }

            else if (ScName == "FrmOEEReport")
            {
                FrmCLS.FrmOEEReportSp = (SWOT_MFG.FrmOEEReport)Frm;
            }
            else if (ScName == "HundiGRNPndRpt")
            {
                FrmCLS.FrmHundiGRNPendingReportsp = (SWOT_MFG.FrmHundiGRNPendingReport)Frm;
            }
            else if (ScName == "OTCalculationNew")
            {
                FrmCLS.FrmOTCalculationNewsp = (SWOT_MFG.FrmOTCalculationNew)Frm;
            }
            else if (ScName == "RetDcGrnRpt")
            {
                FrmCLS.FrmRetDcGrnReportSp = (SWOT_MFG.FrmRetDcGrnReport)Frm;
            }
            else if (ScName == "Graph")
            {
                FrmCLS.FrmGraphicalRptsp = (SWOT_MFG.FrmGraphicalRpt)Frm;
            }
            else if (ScName == "ToolFamily")
            {
                FrmCLS.ToolFamilySp = (SWOT_MFG.FrmToolFamilyMaster)Frm;
            }
            else if (ScName == "GateOutPend")
            {
                FrmCLS.FrmGateOutwardPendRptSp = (SWOT_MFG.FrmGateOutwardPendRpt)Frm;
            }
            else if (ScName == "MinStockRpt")
            {
                FrmCLS.FrmMinStockAlertRptsp = (SWOT_MFG.FrmMinStockAlertRpt)Frm;
            }
            else if (ScName == "TariffheadReport")
            {
                FrmCLS.FrmTariffHeadReportSp = (SWOT_MFG.FrmTariffHeadReport)Frm;
            }
            else if (ScName == "InOutHist")
            {
                FrmCLS.FrmInwardOutwardHistorySp = (SWOT_MFG.FrmInwardOutwardHistory)Frm;
            }
            else if (ScName == "RetDcSummReport")
            {
                FrmCLS.FrmReturableDCSummaryReportSp = (SWOT_MFG.FrmReturableDCSummaryReport)Frm;
            }
            else if (ScName == "FrmVendorReport")
            {
                FrmCLS.FrmVendorReportSp = (SWOT_MFG.FrmVendorReport)Frm;
            }
            else if (ScName == "GRNGateInwardPendingRpt")
            {
                FrmCLS.FrmGRNGateInwardPendRptsp = (SWOT_MFG.FrmGRNGateInwardPendRpt)Frm;
            }
            else if (ScName == "CustRecon")
            {
                FrmCLS.FrmCustStkReconSp = (SWOT_MFG.FrmCustStkRecon)Frm;
            }
            else if (ScName == "CustOpening")
            {
                FrmCLS.FrmCustStkOpeningSp = (SWOT_MFG.FrmCustStkOpening)Frm;
            }
            else if (ScName == "CustomerGRNSummaryReport")
            {
                FrmCLS.GRNSummaryReportSp = (SWOT_MFG.GRNSummaryReport)Frm;
            }

            else if (ScName == "QualitySummaryRpt")
            {
                FrmCLS.FrmQualitySummaryRptSp = (SWOT_MFG.FrmQualitySummaryRpt)Frm;
            }

            else if (ScName == "Popup")
            {
                FrmCLS.SFrmGSTPopUpSp = (SWOT_MFG.FrmGSTPopUp)Frm;
            }


            else if (ScName == "FlashSC")
            {
                FrmCLS.FrnFlashSCSp = (SWOT_MFG.FrnFlashSC)Frm;
            }

            else if (ScName == "ToolMaster")
            {
                FrmCLS.FrmToolMastersp = (SWOT_MFG.FrmToolMaster)Frm;
            }
            else if (ScName == "FlowApproval")
            {
                FrmCLS.FrmFlowProcessApprovalSp = (SWOT_MFG.FrmFlowProcessApproval)Frm;
            }
            else if (ScName == "SubGroupCost")
            {
                FrmCLS.FrmSubGroupCostSP = (SWOT_MFG.FrmSubGroupCost)Frm;
            }
            else if (ScName == "MainGroup")
            {
                FrmCLS.FrmMainGroupMasterCostSp = (SWOT_MFG.FrmMainGroupMasterCost)Frm;
            }

            else if (ScName == "CashEntry")
            {
                FrmCLS.CashEntrySp = (SWOT_MFG.CashEntry)Frm;
            }

            else if (ScName == "ShearingLayout")
            {
                FrmCLS.FrmShearingLayoutSp = (SWOT_MFG.FrmShearingLayout)Frm;
            }

            else if (ScName == "PartExpense")
            {
                FrmCLS.frmPartyExpensesUploadSp = (SWOT_MFG.frmPartyExpensesUpload)Frm;
            }

            else if (ScName == "OtherIncomeUp")
            {
                FrmCLS.OtherIncomeUploadSp = (SWOT_MFG.OtherIncomeUpload)Frm;
            }

            else if (ScName == "CustReturnUp")
            {
                FrmCLS.frmCustomerReturnUploadSp = (SWOT_MFG.frmCustomerReturnUpload)Frm;
            }

            else if (ScName == "Costhed")
            {
                FrmCLS.frmCostHeadSp = (SWOT_MFG.frmCostHead)Frm;
            }
            else if (ScName == "Color")
            {
                FrmCLS.FrmColorSp = (SWOT_MFG.FrmColor)Frm;
            }
            else if (ScName == "Expense")
            {
                FrmCLS.ExpenseSp = (SWOT_MFG.frmAccountsExpense)Frm;
            }

            else if (ScName == "BomApproval")
            {
                FrmCLS.BOMApprovalSp = (SWOT_MFG.FrmBOMApproval)Frm;
            }
            else if (ScName == "LedgerMapping")
            {
                FrmCLS.LedgerMappingSp = (SWOT_MFG.FrmLedgerMapping)Frm;
            }
               else if (ScName == "ItemApproval")
            {
                FrmCLS.FrmItemApprovalSp = (SWOT_MFG.FrmItemApproval)Frm;
            }
            else if (ScName == "SCApproval")
            {
                FrmCLS.FrmSubPricePanelApprovalSp = (SWOT_MFG.FrmSubPricePanelApproval)Frm;
            }
            else if (ScName == "Productionrevision")
            {
                FrmCLS.FrmProductionRevisionSp = (SWOT_MFG.FrmProductionRevision)Frm;
            }
            else if (ScName == "OverAllItemStockTrack")
            {
                FrmCLS.FrmItemStockTrackingSp = (SWOT_MFG.FrmItemStockTracking)Frm;
            }
            else if (ScName == "OverAllItemStockTrack1")
            {
                FrmCLS.OverallTransactionItemwiseTrackingSp = (SWOT_MFG.OverallTransactionItemwiseTracking)Frm;
            }
            else if (ScName == "StockWeight")
            {
                FrmCLS.FrmStockValuationWeightSp = (SWOT_MFG.FrmStockValuationWeight)Frm;
            }
            else if (ScName == "RMMAP")
            {
                FrmCLS.FrmRMMappingSp = (SWOT_MFG.FrmRMMapping)Frm;
            }
            else if (ScName == "MaterialConsRpt")
            {
                FrmCLS.MaterialConsumptionReportSp = (SWOT_MFG.MaterialConsumptionReport)Frm;
            }

            else if (ScName == "RotationalShiftReport")
            {
                FrmCLS.RotationalShiftReportSp = (SWOT_MFG.RotationalShiftReport)Frm;
            }

            else if (ScName == "AmortisationSummaryRpt")
            {
                FrmCLS.FrmAmortisationSummaryRptSp = (SWOT_MFG.FrmAmortisationSummaryRpt)Frm;
            }

            else if (ScName == "BusinessVertical")
            {
                FrmCLS.FrmBusinessVerticalSp = (SWOT_MFG.FrmBusinessVertical)Frm;
            }


            else if (ScName == "Jobcard Status")
            {
                FrmCLS.FrmJobCardStatusDetailsSp = (SWOT_MFG.FrmJobCardStatusDetails)Frm;
            }

            else if (ScName == "ShiftChangeMaster")
            {
                FrmCLS.ShiftChangeMasterSp = (SWOT_MFG.FrmShiftChangeMaster)Frm;
            }
            else if (ScName == "CustSupply")
            {
                FrmCLS.FrmCustomerSuppliesSP = (SWOT_MFG.FrmCustomerSupplies)Frm;
            }


            else if (ScName == "GateInwardSummaryRpt")
            {
                FrmCLS.FrmGateInwardSummaryRptSp = (SWOT_MFG.FrmGateInwardSummaryRpt)Frm;
            }

            else if (ScName == "GateOutwardRpt")
            {
                FrmCLS.GateOutwardRptSp = (SWOT_MFG.GateOutwardRpt)Frm;
            }

            else if (ScName == "ProductCost")
            {
                FrmCLS.FrmProductCostSP = (SWOT_MFG.FrmProductCost)Frm;
            }
            else if (ScName == "PrdFamily")
            {
                FrmCLS.FrmProductFamilyMasterSp = (SWOT_MFG.FrmProductFamilyMaster)Frm;
            }
            else if (ScName == "EmployeeMasterReport")
            {
                FrmCLS.EmployeeReportSp = (SWOT_MFG.EmployeeReport)Frm;
            }
            else if (ScName == "WarehouseMaster")
            {
                FrmCLS.FrmWareHousesp = (SWOT_MFG.FrmWareHouse)Frm;
            }


            else if (ScName == "JobcardTransfer")
            {
                FrmCLS.JobcardTransfersp = (SWOT_MFG.FrmJobcardTransfer)Frm;
            }

            else if (ScName == "Ware")
            {
                FrmCLS.Warehousesp = (SWOT_MFG.Warehouse)Frm;
            }
            else if (ScName == "OtherOpen")
            {
                FrmCLS.OtherMaterialOpeningQtySp = (SWOT_MFG.OtherMaterialOpeningQty)Frm;
            }
            else if (ScName == "RMOpen")
            {
                FrmCLS.RMMaterialOpeningQtySp = (SWOT_MFG.RMMaterialOpeningQty)Frm;
            }

            else if (ScName == "ProdRequest")
            {
                FrmCLS.FrmProductionRequestSp = (SWOT_MFG.FrmProductionRequest)Frm;
            }
            else if (ScName == "TransportCost")
            {
                FrmCLS.TransportCostSp = (SWOT_MFG.FrmProcessCostStdTransport)Frm;
            }
            else if (ScName == "ProductionGrn")
            {
                FrmCLS.FrmProductionGrnsp = (SWOT_MFG.FrmProductionGrn)Frm;
            }
            else if (ScName == "frmToolSetup")
            {
                FrmCLS.frmToolSetupSp = (SWOT_MFG.frmToolSetup)Frm;
            }
            else if (ScName == "frmQuotationPreparation")
            {
                FrmCLS.FrmQuotationPreparationSp = (SWOT_MFG.FrmQuotationPreparation)Frm;
            }
            else if (ScName == "WorkCenter")
            {
                FrmCLS.FrmWorkCentersp = (SWOT_MFG.FrmWorkCenter)Frm;
            }
            else if (ScName == "Work")
            {
                FrmCLS.WorkCentersp = (SWOT_MFG.WorkCenter)Frm;

            }
            else if (ScName == "ProductVsSCProcess")
            {
                FrmCLS.FrmProductVcScMappingSP = (SWOT_MFG.FrmProductVcScMapping)Frm;
            }
            else if (ScName == "Operation")
            {
                FrmCLS.FrmOperationSp = (SWOT_MFG.FrmOperation)Frm;
            }
            else if (ScName == "BillofProcess")
            {
                FrmCLS.BillOfProcessSp = (SWOT_MFG.BillOfProcess)Frm;
            }
            else if (ScName == "ScrapApp")
            {
                FrmCLS.FrmScrapAppsp = (SWOT_MFG.FrmScrapApp)Frm;
            }
            else if (ScName == "RepNew")
            {
                FrmCLS.FrmRepNewSp = (SWOT_MFG.FrmRepNew)Frm;
            }

            else if (ScName == "Stock Summary")
            {
                FrmCLS.FrmStockSummarySp = (SWOT_MFG.FrmStockSummary)Frm;
            }
            else if (ScName == "Stock value Summary")
            {
                FrmCLS.FrmStockValuationSp = (SWOT_MFG.FrmStockValuation)Frm;
            }
            else if (ScName == "DespatchVsInvoice")
            {
                FrmCLS.FrmDespatchVsInvoiceSp = (SWOT_MFG.FrmDespatchVsInvoice)Frm;
            }
            else if (ScName == "CaliEntryRpt")
            {

                FrmCLS.CaliEntryReportSp = (SWOT_MFG.CaliEntryReport)Frm;
            }
            else if (ScName == "ScInspRatingReport")
            {
                FrmCLS.SCInspRatingReportSP = (SWOT_MFG.SCInspRatingReport)Frm;
            }
            else if (ScName == "IssueStkRecon")
            {
                FrmCLS.FrmIssueStkReconSp = (SWOT_MFG.FrmIssueStkRecon)Frm;
            }
            else if (ScName == "MatMas")
            {
                FrmCLS.MatMastSp = (SWOT_MFG.frmMatMast)Frm;
            }
            else if (ScName == "CostOfPack")
            {
                FrmCLS.FrmCostofPackingSp = (SWOT_MFG.FrmCostofPacking)Frm;
            }
            else if (ScName == "GateOutward")
            {
                FrmCLS.FrmGateOutwardSp = (SWOT_MFG.FrmGateOutward)Frm;
            }
            else if (ScName == "JobCardPrd")
            {
                FrmCLS.FrmJobCardPrdSp = (SWOT_MFG.FrmJobCardPrd)Frm;
            }
            else if (ScName == "ScrapLedger")
            {
                FrmCLS.ScrapLedgerSp = (SWOT_MFG.ScrapLedger)Frm;
            }
            else if (ScName == "FGStockLedger")
            {
                FrmCLS.FrmFgStockLedgerSp = (SWOT_MFG.FrmFgStockLedger)Frm;
            }
            else if (ScName == "UserRights")
            {
                FrmCLS.UserRightsSp = (SWOT_MFG.UserRights)Frm;
            }
            else if (ScName == "RotationalShift")
            {
                FrmCLS.RotationalShiftSp = (SWOT_MFG.FrmRotationalShift)Frm;
            }
            else if (ScName == "InvoiceRptNew")
            {
                FrmCLS.InvoiceReportNewSp = (SWOT_MFG.InvoiceReportNew)Frm;
            }
            else if (ScName == "WorkOrderRpt")
            {
                FrmCLS.WorkOrderRptSp = (SWOT_MFG.WorkOrderRpt)Frm;
            }
            else if (ScName == "CheckRelease")
            {
                FrmCLS.CheckReleaseSp = (SWOT_MFG.FrmCheckRelease)Frm;
            }
            else if (ScName == "RawMatStdPlanning")
            {
                FrmCLS.RawMaterialStdPlanningReportsp = (SWOT_MFG.RawMaterialStdPlanningReport)Frm;
            }
            else if (ScName == "AssetDetails")
            {
                FrmCLS.AssetDetailsp = (SWOT_MFG.FrmAssetDetailRpt)Frm;
            }

            else if (ScName == "ShearingProdEntry")
            {
                FrmCLS.FrmShearingProdEntrySp = (SWOT_MFG.FrmShearingProdEntry)Frm;
            }

            else if (ScName == "OTAllocationRpt")
            {
                FrmCLS.OTAllocationRptSp = (SWOT_MFG.OTAllocationRpt)Frm;
            }
            else if (ScName == "UserRoleMaster")
            {
                FrmCLS.UserRoleMasterSp = (SWOT_MFG.UserRoleMaster)Frm;
            }
            else if (ScName == "RuleEngine")
            {
                FrmCLS.FrmRuleEngineSp = (SWOT_MFG.FrmRuleEngine)Frm;
            }
            else if (ScName == "SaleClassfication")
            {
                FrmCLS.CustWoItemSp = (SWOT_MFG.CustWoItem)Frm;
            }
            else if (ScName == "CustLedger")
            {
                FrmCLS.CustomerLedgerSp = (SWOT_MFG.CustomerLedger)Frm;
            }
            else if (ScName == "CustGrnVsDcLedger")
            {
                FrmCLS.CustomerGrnVsDcLedgersp = (SWOT_MFG.CustomerGrnVsDcLedger)Frm;
            }

            else if (ScName == "SCRecon")
            {
                FrmCLS.frmScReconSp = (SWOT_MFG.frmScRecon)Frm;
            }
            //else if (ScName == "VppEligiable")
            //{
            //    FrmCLS.FrmVppPayapleSp = (SWOT_MFG.FrmVppPayaple)Frm;
            //}

            else if (ScName == "ChainStoreAnalysis")
            {
                FrmCLS.FrmChainStroeAnalysisReportSp = (SWOT_MFG.FrmChainStroeAnalysisReport)Frm;
            }

            else if (ScName == "WOInvPndRpt")
            {
                FrmCLS.FrmWOInvPndRptSp = (SWOT_MFG.FrmWOInvPndRpt)Frm;
            }

            else if (ScName == "SchDesRpt")
            {
                FrmCLS.FrmSchDesRptSp = (SWOT_MFG.FrmSchDesRpt)Frm;
            }

            else if (ScName == "EnqQuotpnd")
            {
                FrmCLS.EnquiryQuotPndRptSp = (SWOT_MFG.EnquiryQuotPending)Frm;
            }
            else if (ScName == "SpecialOperation")
            {
                FrmCLS.SpecialOperationSp = (SWOT_MFG.FrmSpecialOperation)Frm;
            }

                /*BUDGET*/
            else if (ScName == "BudgetProposal")
            {
                FrmCLS.BudgetProposalSp = (SWOT_MFG.FrmBudgetProposal)Frm;
            }
            else if (ScName == "LedgerMapping")
            {
                FrmCLS.LedgerMappingSp = (SWOT_MFG.FrmLedgerMapping)Frm;
            }

         
            else if (ScName == "FrmEnquiry")
            {
                FrmCLS.FrmEnquirySp = (SWOT_MFG.FrmEnquiry)Frm;
            }
            else if (ScName == "Frmquotation")
            {
                FrmCLS.FrmquotationSp = (SWOT_MFG.Frmquotation)Frm;
            }




                /* NPD MASTER */

            #region NPD

            else if (ScName == "TimingPlan")
            {
                FrmCLS.FrmTimingPlanSp = (SWOT_MFG.FrmTimingPlan)Frm;
            }

            else if (ScName == "OrderReview")
            {
                FrmCLS.FrmOrderReviewCheckListSp = (SWOT_MFG.FrmOrderReviewCheckList)Frm;
            }

            else if (ScName == "APQPMeasurableScreen")
            {
                FrmCLS.FrmAPQPMeasurablesSp = (SWOT_MFG.FrmAPQPMeasurables)Frm;
            }

            else if (ScName == "PackingEvaluation")
            {
                FrmCLS.FrmPackingEvaluationSp = (SWOT_MFG.FrmPackingEvaluation)Frm;
            }

            else if (ScName == "MSA")
            {
                FrmCLS.FrmMSASp = (SWOT_MFG.FrmMSA)Frm;
            }

            else if (ScName == "AnalysisPlan")
            {
                FrmCLS.FrmMeasurementSysPlanSp = (SWOT_MFG.FrmMeasurementSysPlan)Frm;
            }

            else if (ScName == "OperationStandard")
            {
                FrmCLS.FrmOperationStandardSp = (SWOT_MFG.FrmOperationStandard)Frm;
            }
            else if (ScName == "FMEA")
            {
                FrmCLS.FrmFMEASp = (SWOT_MFG.FrmFMEA)Frm;
            }

            else if (ScName == "CharacteristicMatrix")
            {
                FrmCLS.FrmCharacteristicMatrixSp = (SWOT_MFG.FrmCharacteristicMatrix)Frm;
            }

            else if (ScName == "ProcessFlowDiagram")
            {
                FrmCLS.FrmProcessNPDFlowChartSp = (SWOT_MFG.FrmProcessNPDFlowChart)Frm;
            }
            else if (ScName == "PackingStandard")
            {
                FrmCLS.FrmPackingStandardSp = (SWOT_MFG.FrmPackingStandard)Frm;
            }

            else if (ScName == "NPDTeamFeasibilty")
            {
                FrmCLS.FrmNPDTeamFeasbilitySp = (SWOT_MFG.FrmNPDTeamFeasbility)Frm;
            }

            else if (ScName == "SpecialCharacteristics")
            {
                FrmCLS.FrmProcessSpecialCharSp = (SWOT_MFG.FrmProcessSpecialChar)Frm;
            }
            else if (ScName == "NETG")
            {
                FrmCLS.FrmNETGSp = (SWOT_MFG.FrmNETG)Frm;
            }
            else if (ScName == "FMEA")
            {
                FrmCLS.FrmFMEASp = (SWOT_MFG.FrmFMEA)Frm;
            }
            else if (ScName == "CFT")
            {
                FrmCLS.FrmCFTSp = (SWOT_MFG.FrmCFT)Frm;
            }
            else if (ScName == "SpecialCharacteristics")
            {
                FrmCLS.FrmProcessSpecialCharSp = (SWOT_MFG.FrmProcessSpecialChar)Frm;
            }
            else if (ScName == "ProcessControl")
            {
                FrmCLS.FrmStatisticalProcessCtrlSp = (SWOT_MFG.FrmStatisticalProcessCtrl)Frm;
            }
            else if (ScName == "BOMD")
            {
                FrmCLS.FrmBillOfMaterialSp = (SWOT_MFG.FrmBillOfMaterial)Frm;
            }
            else if (ScName == "NPDRiskAnalysis")
            {
                FrmCLS.FrmNPDRiskAnalysisSp = (SWOT_MFG.FrmNPDRiskAnalysis)Frm;
            }
            else if (ScName == "NPDProcessInput")
            {
                FrmCLS.FrmNPDProcessInputSp = (SWOT_MFG.FrmNPDProcessInput)Frm;
            }
            else if (ScName == "FeasibilityReviewRep")
            {
                FrmCLS.FrmFeasibilityReviewRepSp = (SWOT_MFG.FrmFeasibilityReviewRep)Frm;
            }
            //else if (ScName == "NPDPartMasterNew")
            //{
            //    FrmCLS.FrmNPDPartMasterSp = (SWOT_MFG.FrmNPDPartMaster)Frm;
            //}
            else if (ScName == "NPDModulePartMaster")
            {
                FrmCLS.FrmNPDModulePartMasterSp = (SWOT_MFG.FrmNPDModulePartMaster)Frm;
            }

            #endregion
            # region Hrms
                
            /***** MASTER ********/
            else if (ScName == "FrmCompanyProfile")
            {
                FrmCLS.FrmCompanyProfileSp = (SWOT_MFG.FrmCompanyProfile)Frm;
            }

            else if (ScName == "FrmInterviewFactors")
            {
                FrmCLS.FrmInterviewFactorsSp = (SWOT_MFG.FrmInterviewFactors)Frm;
            }

            else if (ScName == "Frmterms")
            {
                FrmCLS.FrmtermsSp = (SWOT_MFG.Frmterms)Frm;
            }

            else if (ScName == "FrmIAppraisalFactors")
            {
                FrmCLS.FrmIAppraisalFactorsSp = (SWOT_MFG.FrmIAppraisalFactors)Frm;
            }

            else if (ScName == "FrmIAssesmentFactors")
            {
                FrmCLS.FrmIAssesmentFactorsSp.ShowRecords(this);
            }

            else if (ScName == "FrmIAssesmentConFactors")
            {
                FrmCLS.FrmIAssesmentConFactorsSp.ShowRecords(this);
            }

            else if (ScName == "FrmAssesmentConDetails")
            {
                FrmCLS.FrmAssesmentConDetailsSp = (SWOT_MFG.FrmAssesmentConDetails)Frm;
            }

            else if (ScName == "FrmQuestionaries")
            {
                FrmCLS.FrmQuestionariesSp = (SWOT_MFG.FrmQuestionaries)Frm;
            }

           

            /***** TRANSACTION ********/
                  else if (ScName == "FrmCallLetter")
            {
                FrmCLS.FrmCallLetterSp = (SWOT_MFG.FrmCallLetter)Frm;
            }

            else if (ScName == "FrmInterviewProcess")
            {
                FrmCLS.FrmInterviewProcessSp = (SWOT_MFG.FrmInterviewProcess)Frm;
            }

            else if (ScName == "FrmOfferLetter")
            {
                FrmCLS.FrmOfferLetterSp = (SWOT_MFG.FrmOfferLetter)Frm;
            }

            else if (ScName == "FrmJoining")
            {
                FrmCLS.FrmJoiningSp = (SWOT_MFG.FrmJoining)Frm;
            }
            else if (ScName == "Frmconfirmation")
            {
                FrmCLS.FrmconfirmationSp = (SWOT_MFG.Frmconfirmation)Frm;
            }

            else if (ScName == "FrmInduction")
            {
                FrmCLS.FrmInductionSp = (SWOT_MFG.FrmInduction)Frm;
            }

            else if (ScName == "FrmPerformance")
            {
                FrmCLS.FrmPerformanceSp = (SWOT_MFG.FrmPerformance)Frm;
            }

            else if (ScName == "FrmInterviewProcess")
            {
                FrmCLS.FrmInterviewProcessSp = (SWOT_MFG.FrmInterviewProcess)Frm;
            }
            else if (ScName == "FrmService")
            {
                FrmCLS.FrmServiceSp = (SWOT_MFG.FrmService)Frm;
            }
            else if (ScName == "PurIndentVsPoReport")
            {
                FrmCLS.FrmPurIndentVsPoReportSp = (SWOT_MFG.FrmPurIndentVsPoReport)Frm;
            }

         
           #endregion


            #region Payroll

            /***** MASTER ********/
            else if (ScName == "InOutDetails")
            {
                FrmCLS.FrmInOutDetailssp = (SWOT_MFG.FrmInOutDetails)Frm;
            }
            else if (ScName == "DepartmentMaster")
            {
                FrmCLS.FrmDepartmentsp = (SWOT_MFG.FrmDepartment)Frm;
            }

            else if (ScName == "Estimation")
            {
                FrmCLS.FrmOTEstimationsp = (SWOT_MFG.FrmOTEstimation)Frm;
            }

            else if (ScName == "ContractWorker")
            {
                FrmCLS.FrmContractWorkersp = (SWOT_MFG.FrmContractWorker)Frm;
            }

            else if (ScName == "EsiRpt")
            {
                FrmCLS.FrmEsiRptSp = (SWOT_MFG.FrmEsiRpt)Frm;
            }
            else if (ScName == "PunchReport")
            {
                FrmCLS.PunchReportSp = (SWOT_MFG.PunchReport)Frm;
            }
            else if (ScName == "Bonus")
            {
                FrmCLS.FrmBonussp = (SWOT_MFG.FrmBonus)Frm;
            }
            else if (ScName == "BataUpdation")
            {
                FrmCLS.FrmBataUpdationsSp = (SWOT_MFG.FrmBataUpdations)Frm;
            }
            else if (ScName == "DesignationMaster")
            {
                FrmCLS.FrmDesignationsp = (SWOT_MFG.FrmDesignation)Frm;
            }
            else if (ScName == "Allocation")
            {
                FrmCLS.FrmOTAllocationsp = (SWOT_MFG.FrmOTAllocation)Frm;
            }
            else if (ScName == "GradeMaster")
            {
                FrmCLS.FrmGradeMasterSp = (SWOT_MFG.FrmGradeMaster)Frm;
            }
            else if (ScName == "EmployeeType")
            {
                FrmCLS.FrmEmployeeTypeSp = (SWOT_MFG.FrmEmployeeType)Frm;
            }
            else if (ScName == "LoanOutStandRpt")
            {
                FrmCLS.FrmLoanOutStandRptSp = (SWOT_MFG.FrmLoanOutStandRpt)Frm;
            }

            else if (ScName == "MobileDeDuction")
            {
                FrmCLS.FrmMobileDeductionSp = (SWOT_MFG.FrmMobileDeduction)Frm;
            }


            else if (ScName == "Division")
            {
                FrmCLS.FrmDivisionSp = (SWOT_MFG.FrmDivision)Frm;
            }


            else if (ScName == "LTAReimbruse")
            {
                FrmCLS.FrmLTAReimbrusementsp = (SWOT_MFG.FrmLTAReimbrusement)Frm;
            }


            else if (ScName == "EmployeeCategory")
            {
                FrmCLS.FrmEmployeeCategorySp = (SWOT_MFG.FrmEmployeeCategory)Frm;
            }

            else if (ScName == "EmployeeMaster")
            {
                FrmCLS.FrmEmployeesp = (SWOT_MFG.FrmEmployee)Frm;
            }
            else if (ScName == "CalenderYear")
            {
                FrmCLS.FrmNonWorkingSaturdaysp = (SWOT_MFG.FrmNonWorkingSaturday)Frm;
            }
            else if (ScName == "LeaveCalenderYear")
            {
                FrmCLS.FrmLeaveCalendersp = (SWOT_MFG.FrmLeaveCalender)Frm;
            }
            else if (ScName == "ApprovalMaster")
            {
                FrmCLS.FrmApprovalMastersp = (SWOT_MFG.FrmApprovalMaster)Frm;
            }
            else if (ScName == "PayElementMaster")
            {
                FrmCLS.FrmPayElementsp = (SWOT_MFG.FrmPayElement)Frm;
            }
            else if (ScName == "PaySlipOrder")
            {
                FrmCLS.FrmPaySlipOrdersp = (SWOT_MFG.FrmPaySlipOrder)Frm;
            }
            else if (ScName == "PayElementCalc")
            {
                FrmCLS.FrmElementCalcFixsp = (SWOT_MFG.FrmElementCalcFix)Frm;
            }
            else if (ScName == "LeaveOpening")
            {
                FrmCLS.FrmLeaveOpeningsp = (SWOT_MFG.FrmLeaveOpening)Frm;
            }
            else if (ScName == "LoginEmployeeMaster")
            {
                FrmCLS.FrmLogEmployeesp = (SWOT_MFG.FrmLoginEmployee)Frm;
            }
            else if (ScName == "Shift")
            {
                FrmCLS.FrmShiftsp = (SWOT_MFG.FrmShift)Frm;
            }


            else if (ScName == "ElementCondition")
            {
                FrmCLS.FrmElementConditionSp = (SWOT_MFG.FrmElementCondition)Frm;
            }

            else if (ScName == "MobileDetails")
            {
                FrmCLS.FrmMobileDetailsSp = (SWOT_MFG.FrmMobileDetails)Frm;
            }


            else if (ScName == "EmpLocMap")
            {
                FrmCLS.FrmEmpLocMapSp = (SWOT_MFG.FrmEmpLocMap)Frm;
            }

            /***** TRANSACTION ********/
            else if (ScName == "AttendanceChange")
            {
                FrmCLS.AttendanceChangesp = (SWOT_MFG.FrmAttendanceChange)Frm;
            }
            else if (ScName == "RotationalShiftChange")
            {
                FrmCLS.RotationalShiftChangesp = (SWOT_MFG.RotationalShiftChange)Frm;
            }
            else if (ScName == "SalaryManualAmount")
            {
                FrmCLS.FrmSalaryManualAmountSp = (SWOT_MFG.FrmSalaryManualAmount)Frm;
            }
            else if (ScName == "PayElementMap")
            {
                FrmCLS.FrmPayElementMappsp = (SWOT_MFG.FrmPayElementMapp)Frm;
            }
            else if (ScName == "EmpPayEleMap")
            {
                FrmCLS.FrmEmpPayEleMapsp = (SWOT_MFG.FrmEmpPayEleMap)Frm;
            }

            else if (ScName == "LeaveRequestEmp")
            {
                FrmCLS.FrmLeaveRequestEmpSp = (SWOT_MFG.FrmLeaveRequestEmp)Frm;

            }
            else if (ScName == "LeaveRequestApprovalEmp")
            {
                FrmCLS.FrmLeaveRequestApprovalSp = (SWOT_MFG.FrmLeaveRequestApproval)Frm;

            }

            else if (ScName == "PermissionRequestApprovalEmp")
            {
                FrmCLS.FrmPermissionApprovalSp = (SWOT_MFG.FrmPermissionApproval)Frm;

            }
            else if (ScName == "LoanRequest")
            {
                FrmCLS.FrmLoanRequestsp = (SWOT_MFG.FrmLoanRequest)Frm;
            }
            else if (ScName == "ResignationForm")
            {
                FrmCLS.FrmResignationFormsp = (SWOT_MFG.FrmResignationForm)Frm;
            }
            else if (ScName == "OTForm")
            {
                FrmCLS.FrmOverTimeRequestsp = (SWOT_MFG.FrmOverTimeRequest)Frm;
            }
            else if (ScName == "PermissionForm")
            {
                FrmCLS.FrmPermissionRequestsp = (SWOT_MFG.FrmPermissionRequest)Frm;
            }
            else if (ScName == "UserAccount")
            {
                FrmCLS.FrmCreateAccountsp = (SWOT_MFG.FrmCreateAccount)Frm;
            }
            else if (ScName == "LoanApproval")
            {
                FrmCLS.FrmLoanApprovalsp = (SWOT_MFG.FrmLoanApproval)Frm;
            }
            else if (ScName == "LoanSplitUp")
            {
                FrmCLS.FrmLoanSplitUpsp = (SWOT_MFG.FrmLoanSplitUp)Frm;
            }
            else if (ScName == "PaySlip")
            {
                FrmCLS.FrmPaySlipsp = (SWOT_MFG.FrmPaySlip)Frm;
            }
            else if (ScName == "AttendanceEntry")
            {
                FrmCLS.FrmAttendanceEntryMainsp = (SWOT_MFG.FrmAttendanceEntryMain)Frm;
            }

            else if (ScName == "Attendance")
            {
                FrmCLS.FrmAttendancesp = (SWOT_MFG.FrmAttendance)Frm;
            }
            else if (ScName == "OTCONFIRMATION")
            {
                FrmCLS.FrmOTConfirmationsp = (SWOT_MFG.FrmOTConfirmation)Frm;
            }
            else if (ScName == "OTCALCULATION")
            {
                FrmCLS.FrmOTCalculationsp = (SWOT_MFG.FrmOTCalculation)Frm;
            }

            else if (ScName == "LoanExemption")
            {
                FrmCLS.FrmLoanExemptionsp = (SWOT_MFG.FrmLoanExemption)Frm;
            }

            else if (ScName == "PermissionRequestEmp")
            {
                FrmCLS.FrmPermissionRequestEmpsp = (SWOT_MFG.FrmPermissionRequestEmp)Frm;
            }
            else if (ScName == "ResignationApproval")
            {
                FrmCLS.FrmResignationApprovalsp = (SWOT_MFG.FrmResignationApproval)Frm;
            }
            else if (ScName == "Reimbruse")
            {
                FrmCLS.FRmReimbrusementsp = (SWOT_MFG.FRmReimbrusement)Frm;
            }

            else if (ScName == "SalProRpt")
            {
                FrmCLS.SalaryProcessRptSp = (SWOT_MFG.SalaryProcessRpt)Frm;
            }

            else if (ScName == "FandF")
            {
                FrmCLS.FrmFandFSettsp = (SWOT_MFG.FrmFandFSett)Frm;
            }

            else if (ScName == "PFRpt")
            {
                FrmCLS.FrmPFRptSp = (SWOT_MFG.FrmPFRpt)Frm;
            }
            else if (ScName == "Form25")
            {
                FrmCLS.Form25RptSp = (SWOT_MFG.Form25Rpt)Frm;
            }

            else if (ScName == "Laber")
            {
                FrmCLS.FrmLWFsp = (SWOT_MFG.FrmLWF)Frm;
            }

            #endregion

           

            #region Purchase

            /***** MASTER ********/
            else if (ScName == "Vendor")
            {
                FrmCLS.FrmVendorsp = (SWOT_MFG.FrmVendor)Frm;
            }
            else if (ScName == "OpeningStock")
            {
                FrmCLS.FrmStockopeningSp = (SWOT_MFG.FrmStockopening)Frm;
            }


            else if (ScName == "SupQuptComp")
            {
                FrmCLS.FrmSuppQuotComparSp = (SWOT_MFG.FrmSuppQuotCompar)Frm;
            }
            else if (ScName == "SubOper")
            {
                FrmCLS.FrmSubconOprMapSp = (SWOT_MFG.FrmSubconOprMap)Frm;
            }
            else if (ScName == "MRP")
            {
                FrmCLS.FrmMRPSp = (SWOT_MFG.FrmMRP)Frm;
            }
            else if (ScName == "Service")
            {
                FrmCLS.FrmServiceMasterSp = (SWOT_MFG.FrmServiceMaster)Frm;
            }
            else if (ScName == "ServicePo")
            {
                FrmCLS.FrmServicePosp = (SWOT_MFG.FrmServicePo)Frm;
            }
            else if (ScName == "BOM")
            {
                FrmCLS.FrmBomSp = (SWOT_MFG.FrmBom)Frm;
            }
            else if (ScName == "BOM1")
            {
                FrmCLS.FrmBom1Sp = (SWOT_MFG.FrmBom1)Frm;
            }
            else if (ScName == "ClassMaster")
            {
                FrmCLS.FrmClasssp = (SWOT_MFG.FrmClass)Frm;
            }
            else if (ScName == "MFGLocation")
            {
                FrmCLS.FrmMFGLocationSp = (SWOT_MFG.FrmMFGLocation)Frm;
            }
            else if (ScName == "ItemDetails")
            {
                FrmCLS.FrmItemDetailssp = (SWOT_MFG.FrmItemDetails)Frm;
            }
            //else if (ScName == "GroupMaster")
            //{
            //    FrmCLS.FrmGroupMasterSp = (SWOT_MFG.FrmGroupMaster)Frm;
            //}

            else if (ScName == "CategoryMaster")
            {
                FrmCLS.FrmCategoryMasterSp = (SWOT_MFG.FrmCategoryMaster)Frm;
            }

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

            else if (ScName == "SCPo")
            {
                FrmCLS.FrmSCPOSp = (SWOT_MFG.FrmSCPO)Frm;
            }

            else if (ScName == "SupSch")
            {
                FrmCLS.FrmSupSchSp = (SWOT_MFG.FrmSupSch)Frm;
            }

            else if (ScName == "SupSchPoAmd")
            {
                FrmCLS.FrmSupSchPOAmdSp = (SWOT_MFG.FrmSupSchPOAmd)Frm;
            }

            else if (ScName == "SubPoSch")
            {
                FrmCLS.FrmSubConPoSchSp = (SWOT_MFG.FrmSubConPoSch)Frm;
            }
            #endregion

            #region Report (Purchase)
            else if (ScName == "PoSummRpt")
            {
                FrmCLS.FrmPoSummaryRptSp = (SWOT_MFG.FrmPoSummaryRpt)Frm;
            }

            #endregion

            #region Accounts

            /***** MASTER ********/
            else if (ScName == "AccountMaster")
            {
                FrmCLS.FrmAccountMasterSp = (SWOT_MFG.FrmAccountMaster)Frm;
            }

            else if (ScName == "DepitNotePending")
            {
                FrmCLS.FrmDebitNotePendSp = (SWOT_MFG.FrmDebitNotePend)Frm;
            }

            else if (ScName == "BRSReport")
            {
                FrmCLS.FrmBRSReportSp = (SWOT_MFG.FrmBRSReport)Frm;
            }

            else if (ScName == "LedgerRpt")
            {
                FrmCLS.FrmLedgerSp = (SWOT_MFG.FrmLedger)Frm;
            }

            else if (ScName == "DiscountMaster")
            {
                FrmCLS.FrmDiscountMasterSp = (SWOT_MFG.FrmDiscountMaster)Frm;
            }
            else if (ScName == "ClosingStock")
            {
                FrmCLS.FrmClosingStockSp = (SWOT_MFG.FrmClosingStock)Frm;
            }
            else if (ScName == "CustomerReceivable")
            {
                FrmCLS.FrmCustomerReceivableSp = (SWOT_MFG.FrmCustomerReceivable)Frm;
            }
            else if (ScName == "SupplierPayable")
            {
                FrmCLS.FrmSupplierPayableSp = (SWOT_MFG.FrmSupplierPayable)Frm;
            }
            else if (ScName == "DayBook")
            {
                FrmCLS.FrmDayBookSp = (SWOT_MFG.FrmDayBook)Frm;
            }

            else if (ScName == "BRSOpen")
            {
                FrmCLS.FrmBRSOpensp = (SWOT_MFG.FrmBRSOpen)Frm;
            }
            else if (ScName == "SerTaxAbtement")
            {
                FrmCLS.FrmServiceTaxAbatementsp = (SWOT_MFG.FrmServiceTaxAbatement)Frm;
            }
            else if (ScName == "ExpenseJournal")
            {
                FrmCLS.FrmExpenseJournalSp = (SWOT_MFG.FrmExpenseJournal)Frm;
            }
            else if (ScName == "ExpenseJournalGST")
            {
                FrmCLS.FrmExpenseJournalGSTsp = (SWOT_MFG.FrmExpenseJournalGST)Frm;
            }
            else if (ScName == "TaxGroup")
            {
                FrmCLS.FrmTaxGroupsp = (SWOT_MFG.FrmTaxGroup)Frm;
            }

            else if (ScName == "Location")
            {
                FrmCLS.FrmLocationSp = (SWOT_MFG.FrmLocation)Frm;
            }
            else if (ScName == "TDS")
            {
                FrmCLS.FrmTDSCategorysp = (SWOT_MFG.FrmTDSCategory)Frm;
            }
            else if (ScName == "TDSMaster")
            {
                FrmCLS.FrmTDSsp = (SWOT_MFG.FrmTDS)Frm;
            }
            else if (ScName == "GroupHeader")
            {
                FrmCLS.GroupHeaderSp = (SWOT_MFG.GroupHeader)Frm;
            }
            else if (ScName == "AccountCategory")
            {
                FrmCLS.AccountCategorySp = (SWOT_MFG.AccountCategory)Frm;
            }
            else if (ScName == "CostCategory")
            {
                FrmCLS.FrmCostCategorySp = (SWOT_MFG.FrmCostCategory)Frm;
            }

            else if (ScName == "SubGroup")
            {
                FrmCLS.FrmSubGroupSp = (SWOT_MFG.FrmSubGroup)Frm;
            }
            else if (ScName == "Cash")
            {
                FrmCLS.FrmCashBankSp = (SWOT_MFG.FrmCashBank)Frm;
            }
            else if (ScName == "ChangeSubGroup")
            {
                FrmCLS.FrmChangeSubGroupSp = (SWOT_MFG.FrmChangeSubGroup)Frm;
            }
            else if (ScName == "DepreciationMap")
            {
                FrmCLS.FrmDepreciationMapsp = (SWOT_MFG.FrmDepreciationMap)Frm;
            }
            else if (ScName == "FinalSettlement")
            {
                FrmCLS.FrmFinalSettlementsp = (SWOT_MFG.FrmFinalSettlement)Frm;
            }
            else if (ScName == "BankMaster")
            {
                FrmCLS.FrmBankAccountsp = (SWOT_MFG.FrmBankAccount)Frm;
            }
            else if (ScName == "State")
            {
                FrmCLS.FrmStatesp = (SWOT_MFG.FrmState)Frm;
            }
            else if (ScName == "TaxMaster")
            {
                FrmCLS.FrmTaxMasterSp = (SWOT_MFG.FrmTaxMaster)Frm;
            }
            else if (ScName == "SubCostCategory")
            {
                FrmCLS.FrmSubCategorysp = (SWOT_MFG.FrmSubCategory)Frm;
            }
            #region Transaction

            else if (ScName == "EmployeeIT")
            {
                FrmCLS.FrmEmployeeITDetailssp = (SWOT_MFG.FrmEmployeeITDetails)Frm;
            }
            else if (ScName == "SystemJV")
            {
                FrmCLS.FrmSystemJVSp = (SWOT_MFG.FrmSystemJV)Frm;
            }

            else if (ScName == "CustomerReceipt")
            {
                FrmCLS.FrmCustomerReceiptSp = (SWOT_MFG.FrmCustomerReceipt)Frm;
            }
            else if (ScName == "BankReceipt")
            {
                FrmCLS.FrmBankReceiptSp = (SWOT_MFG.FrmBankReceipt)Frm;
            }
            else if (ScName == "CashReceipts")
            {
                FrmCLS.FrmCashReceiptssp = (SWOT_MFG.FrmCashReceipts)Frm;
            }
            else if (ScName == "PurchaseBill")
            {
                FrmCLS.FrmPurchesBillEntrysp = (SWOT_MFG.FrmPurchesBillEntry)Frm;
            }

            else if (ScName == "PurchaseBillGST")
            {
                FrmCLS.FrmPurchesBillEntryGSTsp = (SWOT_MFG.FrmPurchesBillEntryGST)Frm;
            }

            else if (ScName == "PurchaseBillImport")
            {
                FrmCLS.FrmImportPurchaseBillCls = (SWOT_MFG.FrmImportPurchaseBill)Frm;
            }
            else if (ScName == "PurchaseBillImportGST")
            {
                FrmCLS.FrmImportPurchaseBillGSTCls = (SWOT_MFG.FrmImportPurchaseBillGST)Frm;
            }


            else if (ScName == "PurchaseBillCapital")
            {
                FrmCLS.FrmPurchesBillEntryCapsp = (SWOT_MFG.FrmPurchesBillEntryCap)Frm;
            }
            else if (ScName == "CashPayments")
            {
                FrmCLS.FrmCashPaymentssp = (SWOT_MFG.FrmCashPayments)Frm;
            }
            //else if (ScName == "CashPaymentsLoan")
            //{
            //    FrmCLS.FrmCashPaymentsLoansp = (SWOT_MFG.FrmCashPaymentsLoan)Frm;
            //}
            else if (ScName == "CreditNote")
            {
                FrmCLS.FrmCreditNotesp = (SWOT_MFG.FrmCreditNote)Frm;
            }
            else if (ScName == "DebitNote")
            {
                FrmCLS.FrmDebitNotesp = (SWOT_MFG.FrmDebitNote)Frm;
            }
            else if (ScName == "SupplierPayment")
            {
                FrmCLS.FrmSupplierPaymentsp = (SWOT_MFG.FrmSupplierPayment)Frm;
            }
            else if (ScName == "Journal")
            {
                FrmCLS.FrmJournalsp = (SWOT_MFG.FrmJournal)Frm;
            }

            else if (ScName == "GeneralJournal")
            {
                FrmCLS.FrmGenJournalSp = (SWOT_MFG.FrmGenJournal)Frm;
            }
            else if (ScName == "ContraEntry")
            {
                FrmCLS.FrmContraEntrysp = (SWOT_MFG.FrmContraEntry)Frm;
            }
            else if (ScName == "AccountLedger")
            {
                FrmCLS.FrmAccountLedgersp = (SWOT_MFG.FrmAccountLedger)Frm;
            }
            else if (ScName == "BankPayments")
            {
                FrmCLS.FrmBankPaymentssp = (SWOT_MFG.FrmBankPayments)Frm;
            }
            //else if (ScName == "BankPaymentsLaon")
            //{
            //    FrmCLS.FrmBankPaymentsLoansp = (SWOT_MFG.FrmBankPaymentsLoan)Frm;
            //}
            else if (ScName == "Reconciliation")
            {
                FrmCLS.FrmReconciliationSp = (SWOT_MFG.FrmReconciliation)Frm;
            }
            else if (ScName == "MISExpenses")
            {
                FrmCLS.FrmMISExpensesSp = (SWOT_MFG.FrmMISExpenses)Frm;
            }
            else if (ScName == "MISBRS")
            {
                FrmCLS.FrmMISBRSsp = (SWOT_MFG.FrmMISBRS)Frm;
            }
            else if (ScName == "TDSPaymentVoucher")
            {
                FrmCLS.FrmTdsPaymentVouchersp = (SWOT_MFG.FrmTdsPaymentVoucher)Frm;
            }
            else if (ScName == "CheckBookDetails")
            {
                FrmCLS.FrmCheckBookDetailssp = (SWOT_MFG.FrmCheckBookDetails)Frm;
            }
            else if (ScName == "Interest")
            {
                FrmCLS.FrmBankintcalcsp = (SWOT_MFG.FrmBankintcalc)Frm;
            }
            else if (ScName == "SupplierPay")
            {
                FrmCLS.FrmSupplierPaymentAdvisesp = (SWOT_MFG.FrmSupplierPaymentAdvise)Frm;
            }
            //else if (ScName == "VAT")
            //{
            //    FrmCLS.FrmVatArrivalsp = (SWOT_MFG.FrmVatArrival)Frm;
            //}
            else if (ScName == "EmployeeIncomeTax")
            {
                FrmCLS.FrmEmployeeIncomeTaxsp = (SWOT_MFG.FrmEmployeeIncomeTax)Frm;
            }

            #endregion
            #endregion

            #region Store
            else if (ScName == "StockOutward")
            {
                FrmCLS.FrmStockOutwardsp = (SWOT_MFG.FrmStockOutward)Frm;
            }

            else if (ScName == "STInwardNote")
            {
                FrmCLS.FrmSTInwardNoteSp = (SWOT_MFG.FrmSTInwardNote)Frm;
            }
            else if (ScName == "GoodsReceipt(Customer)")
            {
                FrmCLS.FrmCustGrnSp = (SWOT_MFG.FrmCustGrn)Frm;
            }

            else if (ScName == "GoodsReceipt(Supplier)")
            {
                FrmCLS.FrmSupGrnSp = (SWOT_MFG.FrmSupGrn)Frm;
            }


            else if (ScName == "StockJournal")
            {
                FrmCLS.FrmStockJournalSp = (SWOT_MFG.FrmStockJournal)Frm;
            }


            else if (ScName == "ItemReconv")
            {
                FrmCLS.FrmItemStkReConcilationSp = (SWOT_MFG.FrmItemStkReConcilation)Frm;
            }

            else if (ScName == "FinalRecon")
            {
                FrmCLS.FrmFinalStockReconSp = (SWOT_MFG.FrmFinalStockRecon)Frm;
            }

            else if (ScName == "PartRecon")
            {
                FrmCLS.FrmPartStkReConcilationSp = (SWOT_MFG.FrmPartStkReConcilation)Frm;
            }

            else if (ScName == "SCOpenStk")
            {
                FrmCLS.FrmSCOpenStockSp = (SWOT_MFG.FrmSCOpenStock)Frm;
            }

            else if (ScName == "SCGRNSUM")
            {
                FrmCLS.FrmSCGRNSummaryRptSp = (SWOT_MFG.FrmSCGRNSummaryRpt)Frm;
            }

            else if (ScName == "OpenJob")
            {
                FrmCLS.FrmOpenJobSp = (SWOT_MFG.FrmOpenJob)Frm;
            }
            else if (ScName == "OverAllStock")
            {
                FrmCLS.FrmOverAllStockDetailsSp = (SWOT_MFG.FrmOverAllStockDetails)Frm;
            }
            else if (ScName == "Returnable Dc")
            {
                FrmCLS.frmRetDcSp = (SWOT_MFG.frmRetDc)Frm;
            }


            else if (ScName == "SCGrn")
            {
                FrmCLS.FrmSCGrnSp = (SWOT_MFG.FrmSCGrn)Frm;
            }


            else if (ScName == "MatReturn")
            {
                FrmCLS.FrmMatReturnSP = (SWOT_MFG.FrmMatReturn)Frm;
            }
            else if (ScName == "Returnable Grn")
            {
                FrmCLS.frmRetGrnSp = (SWOT_MFG.frmRetGrn)Frm;
            }

            else if (ScName == "JobCard")
            {
                FrmCLS.FrmJobCardSp = (SWOT_MFG.FrmJobCard)Frm;
            }

            else if (ScName == "JobOrder")
            {
                FrmCLS.FrmJobOrderSp = (SWOT_MFG.FrmJobOrder)Frm;
            }


            else if (ScName == "GateInward")
            {
                FrmCLS.FrmGateInwardSp = (SWOT_MFG.FrmGateInward)Frm;
            }

            //else if (ScName == "MaterialIssue")
            //{
            //    FrmCLS.FrmMatIssueSp = (SWOT_MFG.FrmMatIssue)Frm;
            //}
            else if (ScName == "MatReq")
            {
                FrmCLS.FrmMatReqSp = (SWOT_MFG.FrmMatReq)Frm;
            }
            else if (ScName == "DisAssembleMatReq")
            {
                FrmCLS.FrmDisAssembleRequestSp = (SWOT_MFG.FrmDisAssembleRequest)Frm;
            }
            else if (ScName == "Inward")
            {
                FrmCLS.FrmInwardNoteSp = (SWOT_MFG.FrmInwardNote)Frm;
            }

            else if (ScName == "StoreInward")
            {
                FrmCLS.FrmStoreInwardSp = (SWOT_MFG.FrmStoreInward)Frm;
            }

            else if (ScName == "GMI")
            {
                FrmCLS.FrmGenMatIssSp = (SWOT_MFG.FrmGenMatIss)Frm;
            }
            else if (ScName == "DMI")
            {
                FrmCLS.FrmDisAssemblyIssueSp = (SWOT_MFG.FrmDisAssembleIssue)Frm;
            }
            else if (ScName == "Tariff")
            {
                FrmCLS.FrmTariffSp = (SWOT_MFG.FrmTariff)Frm;
            }
            else if (ScName == "StockStatement")
            {
                FrmCLS.FrmStockStatementSp = (SWOT_MFG.FrmStockStatement)Frm;
            }
            else if (ScName == "JobWiseStockRpt")
            {
                FrmCLS.FrmJobCardWiseStockRptSp = (SWOT_MFG.FrmJobCardWiseStockRpt)Frm;
            }
            else if (ScName == "STInOutReport")
            {
                FrmCLS.FrmSTInOutReportSp = (SWOT_MFG.FrmSTInOutReport)Frm;
            }
            else if (ScName == "SCDCVsGRNReport")
            {
                FrmCLS.FrmSCDCVsGRNReportSp = (SWOT_MFG.FrmSCDCVsGRNReport)Frm;
            }

            #endregion

            #region Reports(FrmStoresMDI)

            else if (ScName == "GrnPend")
            {
                FrmCLS.FrmGrnPendingDetailsSp = (SWOT_MFG.FrmGrnPendingDetails)Frm;
            }

            else if (ScName == "SCLedger")
            {
                FrmCLS.FrmSCLedgerCls = (SWOT_MFG.FrmSCLedger)Frm;
            }


            else if (ScName == "IssueStock")
            {
                FrmCLS.FrmItemIssueStkDetSp = (SWOT_MFG.FrmItemIssueStkDet)Frm;
            }

            else if (ScName == "FGLedger")
            {
                FrmCLS.FrmFgLedgerSp = (SWOT_MFG.FrmFgLedger)Frm;
            }


            else if (ScName == "StockLedger")
            {
                FrmCLS.FrmStockLedgerDetailsSp = (SWOT_MFG.FrmStockLedgerDetails)Frm;
            }

            else if (ScName == "ItemStockTrns")
            {
                FrmCLS.FrmItemStockTrnsSp = (SWOT_MFG.FrmItemStockTrns)Frm;
            }

            else if (ScName == "SCDCSumRpt")
            {
                FrmCLS.FrmSCDCSummaryRptSp = (SWOT_MFG.FrmSCDCSummaryRpt)Frm;
            }

            else if (ScName == "PoVsGrnpend")
            {
                FrmCLS.FrmPoVsGRNPendDetailsSp = (SWOT_MFG.FrmPoVsGRNPendDetails)Frm;
            }
            else if (ScName == "JobcardTrace")
            {
                FrmCLS.JobcardTraceabilitySp = (SWOT_MFG.JobcardTraceability)Frm;
            }

            else if (ScName == "RejStock")
            {
                FrmCLS.FrmStockDetailsSp = (SWOT_MFG.FrmStockDetails)Frm;
            }
            else if (ScName == "ScGrnPndRpt")
            {
                FrmCLS.SubContractorGrnPendSp = (SWOT_MFG.SubContractorGrnPend)Frm;
            }
            if (ScName == "MatReqVsIssue")
            {
                FrmCLS.FrmMatReqVsIssueSp = (SWOT_MFG.FrmMatReqVsIssue)Frm;
            }
            else if (ScName == "GRNsummary")
            {
                FrmCLS.FrmGRNSummarySp = (SWOT_MFG.FrmGRNSummary)Frm;
            }
            else if (ScName == "SCDCPndRpt")
            {
                FrmCLS.FrmSCDCPendingReportSp = (SWOT_MFG.FrmSCDCPendingReport)Frm;
            }

            #endregion

            #region Sales

            /***** MASTER ********/

            else if (ScName == "Custom")
            {
                FrmCLS.FrmCustomersp = (SWOT_MFG.FrmCustomer)Frm;
            }

            else if (ScName == "MCSprint")
            {
                FrmCLS.frmMCSprintSp = (SWOT_MFG.frmMCSprint)Frm;
            }


            else if (ScName == "SalesRegisterRpt")
            {
                FrmCLS.SalesRegisterSp = (SWOT_MFG.SalesRegister)Frm;
            }

            //else if (ScName == "ServiceCallRegister")
            //{
            //    FrmCLS.FrmServiceCallRegisterSp = (SWOT_MFG.FrmServiceCallRegister)Frm;
            //}

            if (ScName == "BankSales")
            {
                FrmCLS.FrmBankAccountSalesSp = (SWOT_MFG.FrmBankAccountSales)Frm;
            }
            else if (ScName == "Distributor")
            {
                FrmCLS.FrmDistributorsp = (SWOT_MFG.FrmDistributor)Frm;
            }

            else if (ScName == "CurrencyMaster")
            {
                FrmCLS.FrmCurrencysp = (SWOT_MFG.FrmCurrency)Frm;
            }
            else if (ScName == "UOMMaster")
            {
                FrmCLS.FrmUOMsp = (SWOT_MFG.FrmUOM)Frm;
            }

            else if (ScName == "JcCalendar")
            {
                FrmCLS.FrmJcCalendarsp = (SWOT_MFG.FrmJcCalendar)Frm;
            }
            else if (ScName == "Product")
            {
                FrmCLS.FrmProductDetailssp = (SWOT_MFG.FrmProductDetails)Frm;
            }
            else if (ScName == "AreaMaster")
            {
                FrmCLS.FrmAreaMastersp = (SWOT_MFG.FrmAreaMaster)Frm;
            }
            else if (ScName == "FieldForce")
            {
                FrmCLS.FrmFieldForceSp = (SWOT_MFG.FrmFieldForce)Frm;
            }

            else if (ScName == "Scheme")
            {
                FrmCLS.FrmSchemeConsumersp = (SWOT_MFG.FrmSchemeConsumer)Frm;
            }

            else if (ScName == "SalesReturn")
            {
                FrmCLS.FrmSalesReturnSp = (SWOT_MFG.FrmSalesReturn)Frm;
            }
            else if (ScName == "SalesReturnGST")
            {
                FrmCLS.FrmSalesReturnGSTsp = (SWOT_MFG.FrmSalesReturnGST)Frm;
            }

            //if (ScName == "CustCheque")
            //{
            //    FrmCLS.CustomerChequeDetailsSp = (SWOT_MFG.CustomerChequeDetails)Frm;
            //}  


            /***** TRANSACTION ********/

            else if (ScName == "SalesRetInsp")
            {
                FrmCLS.FrmSalesReturnInspSp = (SWOT_MFG.FrmSalesReturnInsp)Frm;
            }

            //else if (ScName == "CustWo")
            //{
            //    FrmCLS.FrmCustPosp = (SWOT_MFG.FrmCustPo)Frm;
            //}

            //else if (ScName == "Invoice")
            //{
            //    FrmCLS.frmInvoicesp = (SWOT_MFG.frmInvoice)Frm;
            //}
            //else if (ScName == "PricePanel")
            //{
            //    FrmCLS.FrmPricePanelSp = (SWOT_MFG.FrmPricePanel)Frm;
            //}
            else if (ScName == "ExportInvoice")
            {
                FrmCLS.FrmExportInvoicesp = (SWOT_MFG.FrmExportInvoice)Frm;
            }
            else if (ScName == "ARE1")
            {
                FrmCLS.FrmARE1sp = (SWOT_MFG.FrmARE1)Frm;
            }
            else if (ScName == "CT3Entry")
            {
                FrmCLS.FrmCT3Entrysp = (SWOT_MFG.FrmCT3Entry)Frm;
            }

            #endregion

            #region Report(Sales)

            else if (ScName == "InvoiceRpt")
            {
                FrmCLS.InvoiceReportsp = (SWOT_MFG.InvoiceReport)Frm;
            }


            if (ScName == "DespatchDetails")
            {
                FrmCLS.FrmDispatchReportSp = (SWOT_MFG.FrmDispatchReport)Frm;
            }

            else if (ScName == "FGStock")
            {
                FrmCLS.FrmFGListRptSp = (SWOT_MFG.FrmFGListRpt)Frm;
            }
            else if (ScName == "StickerConfig")
            {
                FrmCLS.FrmStickerConfigSp = (SWOT_MFG.FrmStickerConfig)Frm;
            }
            else if (ScName == "PurchaseBillPend")
            {
                FrmCLS.FrmPurchasBillPendSp = (SWOT_MFG.FrmPurchasBillPend)Frm;
            }
            else if (ScName == "CustomerVsMonth")
            {
                FrmCLS.CustomerVsMonthSp = (SWOT_MFG.CustomerVsMonth)Frm;
            }
            else if (ScName == "PartSalesRpt")
            {
                FrmCLS.FrmPartSalesRptsp = (SWOT_MFG.FrmPartSalesRpt)Frm;
            }
            else if (ScName == "HundiGRNRpt")
            {
                FrmCLS.FrmHundiGRNReportSp = (SWOT_MFG.FrmHundiGRNReport)Frm;
            }
            #endregion

            #region Production

            else if (ScName == "SlNoAllocation")
            {
                FrmCLS.FrmSlNoAllocationSp = (SWOT_MFG.FrmSlNoAllocation)Frm;
            }

            else if (ScName == "RetStore")
            {
                FrmCLS.FrmReturnToStoresp = (SWOT_MFG.FrmReturnToStore)Frm;
            }
            else if (ScName == "Mould")
            {
                FrmCLS.FrmMouldsp = (SWOT_MFG.FrmMould)Frm;
            }

            //else if (ScName == "PrdEntry")
            //{
            //    FrmCLS.FrmPrdEntsp = (SWOT_MFG.FrmPrdEnt)Frm;
            //}
            else if (ScName == "ReworkEnt")
            {
                FrmCLS.FrmRwPrdEntsp = (SWOT_MFG.FrmRwPrdEnt)Frm;
            }


            else if (ScName == "ShearingReq")
            {
                FrmCLS.FrmShearingRequestsp = (SWOT_MFG.FrmShearingRequest)Frm;
            }

            else if (ScName == "Machine")
            {
                FrmCLS.FrmMachineSp = (SWOT_MFG.FrmMachine)Frm;
            }

            else if (ScName == "Category")
            {
                FrmCLS.FrmMacCategorySp = (SWOT_MFG.FrmMacCategory)Frm;
            }

            else if (ScName == "Flow")
            {
                FrmCLS.frmFlowProcesssp = (SWOT_MFG.frmFlowProcess)Frm;
            }
            else if (ScName == "JobInitiation")
            {
                FrmCLS.FrmJobInitiationNoteSP = (SWOT_MFG.FrmJobInitiationNote)Frm;
            }

            else if (ScName == "GeneralMatReq")
            {
                FrmCLS.FrmGenMatReqSp = (SWOT_MFG.FrmGenMatReq)Frm;
            }

            else if (ScName == "ProdSchSumm")
            {
                FrmCLS.FrmProdSchSumSp = (SWOT_MFG.FrmProdSchSum)Frm;
            }
            #endregion

            #region Production (Reports)
            else if (ScName == "BOMTreeReport")
            {
                FrmCLS.frmBOMTreeReportSp = (SWOT_MFG.frmBOMTreeReport)Frm;
            }

            else if (ScName == "ProdSummRpt")
            {
                FrmCLS.FrmPructSummRptSp = (SWOT_MFG.FrmPructSummRpt)Frm;
            }

            else if (ScName == "MatRetInsSum")
            {
                FrmCLS.FrmMatRetInsSumSp = (SWOT_MFG.FrmMatRetInsSum)Frm;
            }

            #endregion

            #region Quality

            //Master//

            else if (ScName == "ReasonMas")
            {
                FrmCLS.frmReasonsp = (SWOT_MFG.frmReason)Frm;
            }
            else if (ScName == "InspSummRpt")
            {
                FrmCLS.FrmRecInspRptsp = (SWOT_MFG.FrmRecInspRpt)Frm;
            }
            else if (ScName == "JigFix")
            {
                FrmCLS.FrmFixturesp = (SWOT_MFG.FrmFixture)Frm;
            }
            else if (ScName == "InstrumentMas")
            {
                FrmCLS.FrmInstrumentsp = (SWOT_MFG.FrmInstrument)Frm;
            }
            else if (ScName == "GaugeMas")
            {
                FrmCLS.FrmGaugesp = (SWOT_MFG.FrmGauge)Frm;
            }

                //Transaction//

            else if (ScName == "CalibrationEntry")
            {
                FrmCLS.FrmCaliEntrySp = (SWOT_MFG.FrmCaliEntry)Frm;
            }
            else if (ScName == "CUSTINSP")
            {
                FrmCLS.FrmCustInspsp = (SWOT_MFG.FrmCustInsp)Frm;
            }
            else if (ScName == "SUPPINSP")
            {
                FrmCLS.FrmRecInspsp = (SWOT_MFG.FrmRecInsp)Frm;
            }
            else if (ScName == "MatReturnInspection")
            {
                FrmCLS.FrmMatReturnInspectionShow = (SWOT_MFG.FrmMatReturnInspection)Frm;
            }


            else if (ScName == "InpInsp")
            {
                FrmCLS.FrmInpInspsp = (SWOT_MFG.FrmInpInsp)Frm;
            }

            else if (ScName == "FinalInsp")
            {
                FrmCLS.FrmFinalInspsp = (SWOT_MFG.FrmFinalInsp)Frm;
            }
            else if (ScName == "PreDeliveryInsp")
            {
                FrmCLS.FrmPreDeliveryInspsp = (SWOT_MFG.FrmPreDeliveryInsp)Frm;
            }

            else if (ScName == "InternalFinalInsp")
            {
                FrmCLS.FrmInternalFinalInspectionsp = (SWOT_MFG.FrmInternalFinalInspection)Frm;
            }

            else if (ScName == "ItemSpecification")
            {
                FrmCLS.FrmItemSpecsp = (SWOT_MFG.FrmItemSpec)Frm;
            }

            else if (ScName == "SCInsp")
            {
                FrmCLS.FrmSCInspsp = (SWOT_MFG.FrmSCInsp)Frm;
            }

                //Report//

            else if (ScName == "QualityRating")
            {
                FrmCLS.FrmQualityratingforVendorSp = (SWOT_MFG.FrmQualityratingforVendor)Frm;
            }

            else if (ScName == "InsPending")
            {
                FrmCLS.FrmInsPendingSp = (SWOT_MFG.FrmInsPending)Frm;
            }

            else if (ScName == "MatRetSum")
            {
                FrmCLS.FrmMatRetSumSp = (SWOT_MFG.FrmMatRetSum)Frm;
            }

            else if (ScName == "ScInspRpt")
            {
                FrmCLS.frmsubinsprptsp = (SWOT_MFG.FrmSummaryRpts)Frm;
            }


            #endregion

            #region R&D

            else if (ScName == "RndSupEnquiry")
            {
                FrmCLS.FrmRandDSupEnqSp = (SWOT_MFG.FrmRandDSupEnq)Frm;
            }

            else if (ScName == "RnDSuppQuot")
            {
                FrmCLS.FrmRandDSupQuotSp = (SWOT_MFG.FrmRandDSupQuot)Frm;
            }

            else if (ScName == "RnDPOSupplier")
            {
                FrmCLS.FrmRandDPOSupplierSp = (SWOT_MFG.FrmRandDPOSupplier)Frm;
            }

            else if (ScName == "RnDSuppPOAmd")
            {
                FrmCLS.FrmRandDSuppPOAmdSp = (SWOT_MFG.FrmRandDSuppPOAmd)Frm;
            }

            else if (ScName == "RnDSupSch")
            {
                FrmCLS.FrmRnDSupSchSp = (SWOT_MFG.FrmRnDSupSch)Frm;
            }

            else if (ScName == "RnDGRN")
            {
                FrmCLS.FrmRnDSupGrnSp = (SWOT_MFG.FrmRnDSupGrn)Frm;
            }

            else if (ScName == "RnDSUPPINSP")
            {
                FrmCLS.FrmRnDRecInspSp = (SWOT_MFG.FrmRnDRecInsp)Frm;
            }

            else if (ScName == "RnDJobOrder")
            {
                FrmCLS.FrmRnDJobOrderSp = (SWOT_MFG.FrmRnDJobOrder)Frm;
            }

            else if (ScName == "RnDJobCard")
            {
                FrmCLS.FrmRnDJobCardSp = (SWOT_MFG.FrmRnDJobCard)Frm;
            }

            else if (ScName == "RnDJobInitiation")
            {
                FrmCLS.FrmRnDJobInitiationNoteSp = (SWOT_MFG.FrmRnDJobInitiationNote)Frm;
            }

            #endregion

            #region Excise

            else if (ScName == "RG23A")
            {
                FrmCLS.FrmRG23APartIIsp = (SWOT_MFG.FrmRG23APartII)Frm;
            }

            else if (ScName == "VatArrival")
            {
                FrmCLS.FrmVatArrivalsp = (SWOT_MFG.FrmVatArrival)Frm;
            }

            else if (ScName == "RG23AI")
            {
                FrmCLS.FrmRG23AISp = (SWOT_MFG.FrmRG23AI)Frm;
            }

            else if (ScName == "Annexure1")
            {
                FrmCLS.FrmAnnexureISp = (SWOT_MFG.FrmAnnexureI)Frm;
            }

            else if (ScName == "AnnexureII")
            {
                FrmCLS.FrmAnnexureIISp = (SWOT_MFG.FrmAnnexureII)Frm;
            }

            else if (ScName == "RG23C")
            {
                FrmCLS.FrmRG23CSp = (SWOT_MFG.FrmRG23C)Frm;
            }
            else if (ScName == "ER1")
            {
                FrmCLS.FrmER1Sp = (SWOT_MFG.FrmER1)Frm;
            }
            else if (ScName == "PLA")
            {
                FrmCLS.FrmPLASp = (SWOT_MFG.FrmPLA)Frm;
            }
            else if (ScName == "RG23CII")
            {
                FrmCLS.FrmRG23CIISp = (SWOT_MFG.FrmRG23CII)Frm;
            }
            #endregion

            else if (ScName == "Standard")
            {
                FrmCLS.FrmStandardSp = (SWOT_MFG.FrmStandard)Frm;
            }
            else if (ScName == "Grade")
            {
                FrmCLS.FrmGradesp = (SWOT_MFG.FrmGrade)Frm;
            }

            else if (ScName == "ShearingProductionEntryRpt")
            {
                FrmCLS.FrmShearingProductionRptsp = (SWOT_MFG.FrmShearingProductionRpt)Frm;
            }
            #region Costing

            else if (ScName == "MaterialCategory")
            {
                FrmCLS.FrmMaterialCategorySp = (SWOT_MFG.FrmMaterialCategory)Frm;
            }
            else if (ScName == "BOM New")
            {
                FrmCLS.FrmBomNewSp = (SWOT_MFG.FrmBomNew)Frm;
            }
            else if (ScName == "CompPrice")
            {
                FrmCLS.CompetitorPriceDetailsSp = (SWOT_MFG.Competitor_Price_Details)Frm;
            }
            else if (ScName == "GenStdRevNo")
            {
                FrmCLS.FrmGeneralStandardSp = (SWOT_MFG.FrmGeneralStandard)Frm;
            }
            else if (ScName == "frmMatMast")
            {
                FrmCLS.frmMatMastSp = (SWOT_MFG.frmMatMast)Frm;
            }
            else if (ScName == "frmRawMatStd")
            {
                FrmCLS.frmRawMatStdsSp = (SWOT_MFG.frmRawMatStds)Frm;
            }
            else if (ScName == "ProductPrice")
            {
                FrmCLS.ProductPriceSp = (SWOT_MFG.ProductPrice)Frm;
            }

            #endregion

            else if (ScName == "ProductionGrn")
            {
                FrmCLS.FrmProductionGrnsp = (SWOT_MFG.FrmProductionGrn)Frm;
            }
            else if (ScName == "BomCost")
            {
                FrmCLS.FrmBomCostSp = (SWOT_MFG.FrmBomCost)Frm;
            }
            else if (ScName == "BudgetProposal")
            {
                FrmCLS.BudgetProposalSp = (SWOT_MFG.FrmBudgetProposal)Frm;
            }
            else if (ScName == "LedgerMapping")
            {
                FrmCLS.LedgerMappingSp = (SWOT_MFG.FrmLedgerMapping)Frm;
            }
            else if (ScName == "FrmDocument")
            {
                FrmCLS.FrmDocumentSp = (SWOT_MFG.FrmDocument)Frm;
            }
       

        }
        #endregion

        private void FrmView_Load(object sender, EventArgs e)
        {
            try
            {
                selFlag = false;
                setLblCaption();
                AddListItems();
                HEADERTEXT();
                SW.SWGridColor(GrdSearch);
                GrdSearch.ReadOnly = true;
                SW.SWRowHeaderNo(GrdSearch);

                //if ((MdlAuto.tmpCarryStr != "")&&(MdlAuto.tmpCarryStr != null))
                //{
                //    TxtSearch.Text = MdlAuto.tmpCarryStr.ToString();
                //    //MdlAuto.tmpCarryStr = "";
                //    TxtSearch.Focus();
                //    TxtSearch.DeselectAll();

                //}
                //else
                //{
                TxtSearch.Focus();
                //}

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
            if (MdlAuto.Sfield7 != "")
                LblLableSearch.Text = "By " + MdlAuto.TmpLvwH1 + " / " + MdlAuto.TmpLvwH2 + " / " + MdlAuto.TmpLvwH3 + " ....";
            else if (MdlAuto.Sfield6 != "")
                LblLableSearch.Text = "By " + MdlAuto.TmpLvwH1 + " / " + MdlAuto.TmpLvwH2 + " / " + MdlAuto.TmpLvwH3 + " ....";
            else if (MdlAuto.Sfield5 != "")
                LblLableSearch.Text = "By " + MdlAuto.TmpLvwH1 + " / " + MdlAuto.TmpLvwH2 + " / " + MdlAuto.TmpLvwH3 + " ....";
            else if (MdlAuto.Sfield4 != "")
                LblLableSearch.Text = "By " + MdlAuto.TmpLvwH1 + " / " + MdlAuto.TmpLvwH2 + " / " + MdlAuto.TmpLvwH3 + " ....";
            else if (MdlAuto.Sfield3 != "")
                LblLableSearch.Text = "By " + MdlAuto.TmpLvwH1 + " / " + MdlAuto.TmpLvwH2 + " / " + MdlAuto.TmpLvwH3 + " ....";
            else if (MdlAuto.Sfield2 != "")
                LblLableSearch.Text = "By " + MdlAuto.TmpLvwH1 + " / " + MdlAuto.TmpLvwH2 + " ....";
            else
                LblLableSearch.Text = "By " + MdlAuto.TmpLvwH1 + " ....";
        }

        protected void AddListItems()
        {
            //string your_String = "Hello@Hello&Hello(Hello)";
            //string my_String = Regex.Replace(your_String, @"[^0-9a-zA-Z]+", "");

            if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
            {
                if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld1.Trim()))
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
                if (MdlAuto.ReplaceSearch == 0)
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
                else
                {
                    ////Replace Search 
                    if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield5 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield6 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield7 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield5 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield6 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield5 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield5 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield6 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield7 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield5 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield6 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield5 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield4 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield3 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (replace(replace(replace(replace(replace( ") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%'" + " Or replace(replace(replace(replace(replace(") + MdlAuto.Sfield2 + ",'.',''),' ',''),'-',''),')',''),'(','') Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (replace(replace(replace(replace(replace(") + MdlAuto.Sfield1 + ",'.',''),' ',''),'-',''),')',''),'(','') like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        
                    }
                }
            }

            SqlDataAdapter da = default(SqlDataAdapter);
            DataSet ds = new DataSet();
            SqlConnection co = SW.SwotConnection();
            da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
            da.Fill(ds, "ListItems");
            GrdSearch.DataSource = ds.Tables[0];
            if (GrdSearch.Rows.Count > 0)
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
            if (GrdSearch.Rows.Count > 0 && GrdSearch.SelectedCells.Count > 0)
            {
                listvar = Convert.ToString(GrdSearch.Rows[GrdSearch.CurrentRow.Index].Cells[0].Value);
                if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                {
                    ListSubVar = Convert.ToString(GrdSearch.Rows[GrdSearch.CurrentRow.Index].Cells[1].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                {
                    ListSubVar1 = Convert.ToString(GrdSearch.Rows[GrdSearch.CurrentRow.Index].Cells[2].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                {
                    ListSubVar2 = Convert.ToString(GrdSearch.Rows[GrdSearch.CurrentRow.Index].Cells[3].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                {
                    ListSubVar3 = Convert.ToString(GrdSearch.Rows[GrdSearch.CurrentRow.Index].Cells[4].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                {
                    ListSubVar4 = Convert.ToString(GrdSearch.Rows[GrdSearch.CurrentRow.Index].Cells[5].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                {
                    ListSubVar5 = Convert.ToString(GrdSearch.Rows[GrdSearch.CurrentRow.Index].Cells[6].Value);
                }
                selFlag = true;
            }
        }

        protected void HEADERTEXT()
        {
            if (GrdSearch.Rows.Count > 0 && GrdSearch.SelectedCells.Count > 0)


                if (GrdSearch.SelectedCells.Count == 7)
                {
                    if (MdlAuto.TmpLvwH1 != "")
                    {
                        GrdSearch.Columns[0].HeaderText = MdlAuto.TmpLvwH1;
                        GrdSearch.Columns[0].Width = 140;
                    }
                    if (MdlAuto.TmpLvwH2 != "")
                    {
                        GrdSearch.Columns[1].HeaderText = MdlAuto.TmpLvwH2;
                        GrdSearch.Columns[1].Width = 140;
                    }
                    if (MdlAuto.TmpLvwH3 != "")
                    {
                        GrdSearch.Columns[2].HeaderText = MdlAuto.TmpLvwH3;
                        GrdSearch.Columns[2].Width = 140;
                    }
                    if (MdlAuto.TmpLvwH4 != "")
                    {
                        GrdSearch.Columns[3].HeaderText = MdlAuto.TmpLvwH4;
                        GrdSearch.Columns[3].Width = 140;
                    }
                    if (MdlAuto.TmpLvwH5 != "")
                    {
                        GrdSearch.Columns[4].HeaderText = MdlAuto.TmpLvwH5;
                        GrdSearch.Columns[4].Width = 140;
                    }
                    if (MdlAuto.TmpLvwH6 != "")
                    {
                        GrdSearch.Columns[5].HeaderText = MdlAuto.TmpLvwH6;
                        GrdSearch.Columns[5].Width = 140;
                    }
                    if (MdlAuto.TmpLvwH7 != "")
                    {
                        GrdSearch.Columns[6].HeaderText = MdlAuto.TmpLvwH7;
                        GrdSearch.Columns[6].Width = 140;
                    }
                }
                else if (GrdSearch.SelectedCells.Count == 6)
                {
                    if (MdlAuto.TmpLvwH1 != "")
                    {
                        GrdSearch.Columns[0].HeaderText = MdlAuto.TmpLvwH1;
                        GrdSearch.Columns[0].Width = 164;
                    }
                    if (MdlAuto.TmpLvwH2 != "")
                    {
                        GrdSearch.Columns[1].HeaderText = MdlAuto.TmpLvwH2;
                        GrdSearch.Columns[1].Width = 164;
                    }
                    if (MdlAuto.TmpLvwH3 != "")
                    {
                        GrdSearch.Columns[2].HeaderText = MdlAuto.TmpLvwH3;
                        GrdSearch.Columns[2].Width = 164;
                    }
                    if (MdlAuto.TmpLvwH4 != "")
                    {
                        GrdSearch.Columns[3].HeaderText = MdlAuto.TmpLvwH4;
                        GrdSearch.Columns[3].Width = 164;
                    }
                    if (MdlAuto.TmpLvwH5 != "")
                    {
                        GrdSearch.Columns[4].HeaderText = MdlAuto.TmpLvwH5;
                        GrdSearch.Columns[4].Width = 164;
                    }
                    if (MdlAuto.TmpLvwH6 != "")
                    {
                        GrdSearch.Columns[5].HeaderText = MdlAuto.TmpLvwH6;
                        GrdSearch.Columns[5].Width = 164;
                    }
                }
                else if (GrdSearch.SelectedCells.Count == 5)
                {
                    if (MdlAuto.TmpLvwH1 != "")
                    {
                        GrdSearch.Columns[0].HeaderText = MdlAuto.TmpLvwH1;
                        GrdSearch.Columns[0].Width = 196;
                    }
                    if (MdlAuto.TmpLvwH2 != "")
                    {
                        GrdSearch.Columns[1].HeaderText = MdlAuto.TmpLvwH2;
                        GrdSearch.Columns[1].Width = 193;
                    }
                    if (MdlAuto.TmpLvwH3 != "")
                    {
                        GrdSearch.Columns[2].HeaderText = MdlAuto.TmpLvwH3;
                        GrdSearch.Columns[2].Width = 196;
                    }
                    if (MdlAuto.TmpLvwH4 != "")
                    {
                        GrdSearch.Columns[3].HeaderText = MdlAuto.TmpLvwH4;
                        GrdSearch.Columns[3].Width = 196;
                    }
                    if (MdlAuto.TmpLvwH5 != "")
                    {
                        GrdSearch.Columns[4].HeaderText = MdlAuto.TmpLvwH5;
                        GrdSearch.Columns[4].Width = 196;
                    }
                }
                else if (GrdSearch.SelectedCells.Count == 4)
                {
                    if (MdlAuto.TmpLvwH1 != "")
                    {
                        GrdSearch.Columns[0].HeaderText = MdlAuto.TmpLvwH1;
                        GrdSearch.Columns[0].Width = 246;
                    }
                    if (MdlAuto.TmpLvwH2 != "")
                    {
                        GrdSearch.Columns[1].HeaderText = MdlAuto.TmpLvwH2;
                        GrdSearch.Columns[1].Width = 246;
                    }
                    if (MdlAuto.TmpLvwH3 != "")
                    {
                        GrdSearch.Columns[2].HeaderText = MdlAuto.TmpLvwH3;
                        GrdSearch.Columns[2].Width = 246;
                    }
                    if (MdlAuto.TmpLvwH4 != "")
                    {
                        GrdSearch.Columns[3].HeaderText = MdlAuto.TmpLvwH4;
                        GrdSearch.Columns[3].Width = 246;
                    }
                }

                else if (GrdSearch.SelectedCells.Count == 3)
                {
                    if (MdlAuto.TmpLvwH1 != "")
                    {
                        GrdSearch.Columns[0].HeaderText = MdlAuto.TmpLvwH1;
                        GrdSearch.Columns[0].Width = 328;
                    }
                    if (MdlAuto.TmpLvwH2 != "")
                    {
                        GrdSearch.Columns[1].HeaderText = MdlAuto.TmpLvwH2;
                        GrdSearch.Columns[1].Width = 328;
                    }
                    if (MdlAuto.TmpLvwH3 != "")
                    {
                        GrdSearch.Columns[2].HeaderText = MdlAuto.TmpLvwH3;
                        GrdSearch.Columns[2].Width = 328;
                    }
                }
                else if (GrdSearch.SelectedCells.Count == 2)
                {
                    if (MdlAuto.TmpLvwH1 != "")
                    {
                        GrdSearch.Columns[0].HeaderText = MdlAuto.TmpLvwH1;
                        GrdSearch.Columns[0].Width = 492;
                    }
                    if (MdlAuto.TmpLvwH2 != "")
                    {
                        GrdSearch.Columns[1].HeaderText = MdlAuto.TmpLvwH2;
                        GrdSearch.Columns[1].Width = 492;
                    }
                }
                else
                {
                    if (MdlAuto.TmpLvwH1 != "")
                    {
                        GrdSearch.Columns[0].HeaderText = MdlAuto.TmpLvwH1;
                        GrdSearch.Columns[0].Width = 492;
                    }
                }
        }

        #region ShowRecord Function

        protected void ShowRecord(Form _FrmName, string ScName)
        {
            MdlAuto.ReplaceSearch = 0;
            if (ScName == "REPORT")
            {
                FrmCLS.FrmReportSp.ShowRec();
            }
            else if (ScName == "ShearingPlan")
            {
                FrmCLS.ShearingPlanSP.ShowRecords(this);
            }
            else if (ScName == "IAFTDocuments")
            {
                FrmCLS.IAFTDocumentsSP.ShowRecords(this);
            }
            else if (ScName == "PendingProductionEntry")
            {
                FrmCLS.PendingProductionEntrySp.ShowRecords(this);
            }
            else if (ScName == "UnitCode")
            {
                FrmCLS.UnitVsPartMappingSP.ShowRecords(this);
            }
            else if (ScName == "MaterialRequirementsPlanning")
            {
                FrmCLS.MaterialRequirementsPlanningSP.ShowRecords(this);
            }
            else if (ScName == "MatMap")
            {
                FrmCLS.MaterialMappingSP.ShowRecords(this);
            }
            else if (ScName == "BudgetProposal")
            {
                FrmCLS.BudgetProposalSp.ShowRecords(this);
            }
            else if (ScName == "ModelMaster")
            {
                FrmCLS.frmModelSP.ShowRecords(this);
            }
            else if (ScName == "FrmPlanVsActualReport")
            {
                FrmCLS.FrmPlanVsActualReportSP.ShowRecords(this);
            }
            else if (ScName == "Eway")
            {
                FrmCLS.EwaySP.ShowRecords(this);
            }
            else if (ScName == "FoodDeduction")
            {
                FrmCLS.FoodDeductionSP.ShowRecords(this);
            }
            else if (ScName == "FoodDeductionRpt")
            {
                FrmCLS.FoodDeductionRptSP.ShowRecords(this);
            }

            else if (ScName == "Batch_Creation")
            {
                FrmCLS.Batch_CreationSP.ShowRecords(this);
            }


            else if (ScName == "BatchCreation_Flow_Process")
            {
                FrmCLS.BatchCreation_Flow_Processsp.ShowRecords(this);
            }
           
            else if (ScName == "FrmSalesReturnReport")
            {
                FrmCLS.FrmSalesReturnReportSP.ShowRecords(this);
            }
            else if (ScName == "FrmQualityratingforVendorRams")
            {
                FrmCLS.FrmQualityratingforVendorRamsSP.ShowRecords(this);
            }
          
            else if (ScName == "FrmSubContractorScheduleVsGrnDetails")
            {
                FrmCLS.FrmSubContractorScheduleVsGrnDetailsSP.ShowRecords(this);
            }
            else if (ScName == "DirectGateInward")
            {
                FrmCLS.DirectGateInwardSp.ShowRecords(this);
            }
            else if (ScName == "GateInwardStatusRpt")
            {
                FrmCLS.GateInwardStatusRptSp.ShowRecords(this);
            }
            else if (ScName == "MachineCost")
            {
                FrmCLS.FrmMachineCostSp.ShowRecords(this);
            }
           if (ScName == "RepNew")
            {
                FrmCLS.FrmRepNewSp.ShowRec();
            }
            else if (ScName == "PurIndentVsPoReport")
            {
                FrmCLS.FrmPurIndentVsPoReportSp.ShowRecords(this);
            }
           else if (ScName == "ProcessControl")
           {
               FrmCLS.FrmStatisticalProcessCtrlSp.ShowRecords(this);
           }
           else if (ScName == "QualityManual")
           {
               FrmCLS.FrmQualityManualSp.ShowRecords(this);
           }
           else if (ScName == "PartSubWarranty")
           {
               FrmCLS.FrmPartSubmissionWarrantySp.ShowRecords(this);
           }
           //else if (ScName == "FrmDocument")
           //{
           //    FrmCLS.FrmDocumentSp.ShowRecords(this);
           //}
           else if (ScName == "FrmDocument")
           {
               FrmCLS.FrmDocumentSp.ShowRecords(this);
           }

           else if (ScName == "CostEsti")
           {
               FrmCLS.FrmCostEstimationNewsp.ShowRecords(this);
           }
           else if (ScName == "ThingsDone")
           {
               FrmCLS.FrmThingsGoneRightSp.ShowRecords(this);
           }
           else if (ScName == "MouldSpecification")
           {
               FrmCLS.FrmMouldingSpecificationSp.ShowRecords(this);
           }
           else if (ScName == "TimingPlanTool")
           {
               FrmCLS.FrmTimingPlanToolingandGaugesSp.ShowRecords(this);
           }
           else if (ScName == "Documentation")
           {
               FrmCLS.FrmDocumentationSp.ShowRecords(this);
           }
           else if (ScName == "QPS")
           {
               FrmCLS.FrmQPSSp.ShowRecords(this);
           }
           else if (ScName == "ReqForQuot")
           {
               FrmCLS.FrmReqForQuotSp.ShowRecords(this);
           }
           else if (ScName == "FrmOEEReportNewRam")
           {
               FrmCLS.FrmOEEReportRamssp.ShowRecords(this);
           }
           else if (ScName == "OperationStandard")
           {
               FrmCLS.FrmOperationStandardSp.ShowRecords(this);
           }
           else if (ScName == "PPAPCheck")
           {
               FrmCLS.FrmPPAPCheckListSp.ShowRecords(this);
           }
           else if (ScName == "CheckingList")
           {
               FrmCLS.FrmCheckingAidsListSp.ShowRecords(this);
           }
           else if (ScName == "MaterialCost")
           {
               FrmCLS.FrmMaterialCostSP.ShowRecords(this);
           }
           else if (ScName == "QualityControl")
           {
               FrmCLS.FrmQualityControlSp.ShowRecords(this);
           }
           else if (ScName == "Industrial")
           {
               FrmCLS.FrmIndustrialSp.ShowRecords(this);
           }
           else if (ScName == "ProductQuality")
           {
               FrmCLS.FrmProductQualitySp.ShowRecords(this);
           }
            else if (ScName == "FrmQuotationReport")
            {
                FrmCLS.FrmQuotationReportsp.ShowRecords(this);
            }
            //else if (ScName == "BudgetLedgerChange")
            //{
            //    FrmCLS.FrmBudgetLedgerChangeSp.ShowRecords(this);
            //}
           else if (ScName == "FinalProductIssueReport")
           {
               FrmCLS.FinalProductIssueReportsp.ShowRecords(this);
           }
           else if (ScName == "FrmFinalProductReqestionReport")
           {
               FrmCLS.FrmFinalProductReqestionReportsp.ShowRecords(this);
           }
            else if (ScName == "FrmMachineWorkingHours")
            {
                FrmCLS.FrmMachineWorkingHourssp.ShowRecords(this);
            }
            else if (ScName == "FrmRMStock")
            {
                FrmCLS.FrmRMStocksp.ShowRecords(this);
            }
            else if (ScName == "FrmWorkInProcessStock")
            {
                FrmCLS.FrmWorkInProcessStocksp.ShowRecords(this);
            }
            else if (ScName == "FrmBudgetReport")
            {
                FrmCLS.FrmBudgetReportsp.ShowRecords(this);
            }
            else if (ScName == "ODRequestEmp")
            {
                FrmCLS.FrmODRequestEmpSp.ShowRecords(this);
            }
            else if (ScName == "PayJVmapping")
            {
                FrmCLS.FrmPayrollJvMappingSp.ShowRecords(this);
            }
            else if (ScName == "ReworkMaterialRequest")
            {
                FrmCLS.FrmReworkMaterialRequestSP.ShowRecords(this);
            }
            else if (ScName == "CatMaster")
            {
                FrmCLS.FrmCatMasterSp.ShowRecords(this);
            }
            else if (ScName == "FrmEnquiryReport")
            {
                FrmCLS.FrmEnquiryReportsp.ShowRecords(this);
            }
            else if (ScName == "FrmOEEReportNew")
            {
                FrmCLS.FrmOEEReportNewsp.ShowRecords(this);
            }
            else if (ScName == "FrmOutstandingBills")
            {
                FrmCLS.FrmOutstandingBillssp.ShowRecords(this);
            }
            else if (ScName == "ItemMasterTemplateReport")
            {
                FrmCLS.ItemMasterTemplateReportSp.ShowRecords(this);
            }

            else if (ScName == "FrmNonAccountsPurchaseBillApproval")
            {
                FrmCLS.FrmNonAccountsPurchaseBillApprovalsp.ShowRecords(this);
            }
            else if (ScName == "FrmProductionMachineVsSummary")
            {
                FrmCLS.FrmProductionMachineVsSummarysp.ShowRecords(this);
            }
            else if (ScName == "ApprovedSetup")
            {
                FrmCLS.FrmApprodsp.ShowRecords(this);
            }
            else if (ScName == "ApprovedvalueSetup")
            {
                FrmCLS.FrmAppValueWiseSp.ShowRecords(this);
            }
            else if (ScName == "DesignReg")
            {
                FrmCLS.FrmDesignRegistersp.ShowRecords(this);

            }
            else if (ScName == "OperationOrderMaster")
            {
                FrmCLS.FrmOperationOrderMasterSp.ShowRecords(this);

            }

            else if (ScName == "VendorRating")
            {
                FrmCLS.FrmVendorRatingSp.ShowRecords(this);

            }
            else if (ScName == "FrmPurchaseBillApproval")
            {
                FrmCLS.FrmPurchaseBillApprovalsp.ShowRecords(this);
            }
            else if (ScName == "operationwisedetails")
            {
                FrmCLS.FrmOperationWiseItemDetailsSp.ShowRecords(this);
            }
            else if (ScName == "CertificationList")
            {
                FrmCLS.CertificationListSp.ShowRecords(this);
                //FrmCLS.CertificationListSp = (SWOT_MFG.CertificationList)Frm;
            }

            else if (ScName == "NestingCal")
            {
                FrmCLS.NestingTransSp.ShowRecords(this);
            }

            else if (ScName == "BellowsReport")
            {
                FrmCLS.FrmBellowsReportsp.ShowRecords(this);
            }
            else if (ScName == "FrmNPDFeasibility")
            {
                FrmCLS.FrmNPDFeasibilitysp.ShowRecords(this);
            }
            else if (ScName == "PackingList")
            {
                FrmCLS.FrmPackingListNewSP.ShowRecords(this);
            }
            else if (ScName == "FrmMachineWiseProduction")
            {
                FrmCLS.FrmMachineWiseProductionEntSp.ShowRecords(this);
            }
            else if (ScName == "InvoiceSetting")
            {
                FrmCLS.InvoiceSettingScreensp.ShowRecords(this);
            }

           else if (ScName == "InvoiceEwayBill")
           {
               FrmCLS.frmAutoEWBSP.ShowRecords(this);
           }



            else if (ScName == "MachineMapping")
            {
                FrmCLS.FrmMachineMappingsp.ShowRecords(this);

            }
            else if (ScName == "RmConversionDB")
            {
                FrmCLS.FrmShearingProdEntryDBSp.ShowRecords(this);
            }
            else if (ScName == "StockTransferInspection")
            {
                FrmCLS.FrmStockTransferInspSp.ShowRecords(this);
            }
            else if (ScName == "TurnOverCostingReport")
            {
                FrmCLS.InvoiceCostingReportSP.ShowRecords(this);
            }
            else if (ScName == "StockValueRpt")
            {
                FrmCLS.FrmStockValueReportNSP.ShowRecords(this);
            }
            else if (ScName == "ProductionRejection")
            {
                FrmCLS.FrmProductionProcessSp.ShowRecords(this);
            }
            else if (ScName == "ScInspRatingReport")
            {
                FrmCLS.SCInspRatingReportSP.ShowRecords(this);
            }
            else if (ScName == "MTTR")
            {
                FrmCLS.FrmMTTRMTBRTargetSp.ShowRecords(this);
            }
            else if (ScName == "Feasibility")
            {
                FrmCLS.FrmFeasibilityRegisterSp.ShowRecords(this);
            }

            else if (ScName == "ItemSpecNew")
            {
                FrmCLS.ItemSpecSp.ShowRecords(this);
            }

            else if (ScName == "FeasibilityReviewRep")
            {
                FrmCLS.FrmFeasibilityReviewRepSp.ShowRecords(this);
            }
            else if (ScName == "FinishedGoodCategory")
            {
                FrmCLS.FinishedGoodCategorysp.ShowRecords(this);
            }
            else if (ScName == "TermsCondition")
            {
                FrmCLS.FrmTermsConditionSp.ShowRecords(this);
            }
            //else if (ScName == "NPDPartMaster")
            //{
            //    FrmCLS.FrmNPDPartMasterSp.ShowRecords(this);
            //}

            else if (ScName == "MeterReadingRpt")
            {
                FrmCLS.FrmMeterReadingReportSp.ShowRecords(this);
            }
            else if (ScName == "BreakDownRpt")
            {
                FrmCLS.FrmBreakDownReportSp.ShowRecords(this);
            }
            else if (ScName == "SalaryComparisionReport")
            {
                FrmCLS.FrmSalaryComparisionReportSp.ShowRecords(this);
            }
            else if (ScName == "Material Planning")
            {
                FrmCLS.FrmMaterialPlanningSp.ShowRecords(this);
            }
            else if (ScName == "SCScheduleVsDCRep")
            {
                FrmCLS.FrmScheduleVsDCDetailssp.ShowRecords(this);
            }
           else if (ScName == "QualityRatingRpt")
           {
               FrmCLS.FrmQualityRatingReportsp.ShowRecords(this);
           }
            else if (ScName == "ScheduleVsGrnRep")
            {
                FrmCLS.FrmScheduleVsGRNPendDetailsSp.ShowRecords(this);
            }
            else if (ScName == "CustomerGrnVsDc")
            {
                FrmCLS.FrmCustomerGrnVsDcReportsp.ShowRecords(this);
            }
            else if (ScName == "GSTOnlineReturnsPurchase")
            {
                FrmCLS.FrmGSTPurchaseOnlineReturnsSp.ShowRecords(this);
            }
            else if (ScName == "DefectAnalysis")
            {
                FrmCLS.FrmDefectAnalysissp.ShowRecords(this);
            }
            else if (ScName == "ItemWiseOpening")
            {
                FrmCLS.FrmItemWiseOpeningReportsp.ShowRecords(this);
            }
            else if (ScName == "ScheduleSummaryRep")
            {
                FrmCLS.FrmVendorScheduleSummaryRepsp.ShowRecords(this);
            }
            else if (ScName == "DisAssemblyEntry")
            {
                FrmCLS.FrmDisAssemblyEntrySP.ShowRecords(this);
            }
            else if (ScName == "PoVsGrnAgeing")
            {
                FrmCLS.FrmPoVsGRNAgeingsp.ShowRecords(this);
            }
            else if (ScName == "SCGrnWithoutJobcard")
            {
                FrmCLS.FrmSCGrnWithoutJobcardSp.ShowRecords(this);
            }


           else if (ScName == "Material_Consuption")
           {
               FrmCLS.FrmMaterial_ConsuptionSp.ShowRecords(this);
           }

            else if (ScName == "JCItemWiseSum")
            {
                FrmCLS.FrmJobCardItemSummarySp.ShowRecords(this);
            }
            else if (ScName == "BankStockvalue")
            {
                FrmCLS.FrmBankStockStatement1sp.ShowRecords(this);
            }
            else if (ScName == "FgCoverage")
            {
                FrmCLS.frmFgCoveragesp.ShowRecords(this);

            }
            else if (ScName == "NonCustomerReceivable")
            {
                FrmCLS.FrmNonCustomerReceivablesp.ShowRecords(this);
            }
            else if (ScName == "NonSupplierPayable")
            {
                FrmCLS.FrmNonSupplierPayablesp.ShowRecords(this);
            }

            else if (ScName == "BillType")
            {
                FrmCLS.FrmBillTypesp.ShowRecords(this);
            }
            else if (ScName == "JCItemWise")
            {
                FrmCLS.FrmJobCardItemWiseSp.ShowRecords(this);
            }
            else if (ScName == "DayWiseInsp")
            {
                FrmCLS.FrmDayWiseInspectionSp.ShowRecords(this);
            }
            else if (ScName == "SalesMIS")
            {
                FrmCLS.FrmSalesMISRptSp.ShowRecords(this);
            }
            else if (ScName == "NonAccountsPurchaseBillGST")
            {
                FrmCLS.FrmNonAccountsPurchesBillEntryGSTsp.ShowRecords(this);
            }
            else if (ScName == "NonAccCreditNote")
            {
                FrmCLS.FrmNonAccCreditNotesp.ShowRecords(this);
            }
            else if (ScName == "NonAccDebitNote")
            {
                FrmCLS.FrmNonAccontsDebitNotesp.ShowRecords(this);
            }
            else if (ScName == "APQP")
            {
                FrmCLS.FrmMaterialDiscrepancyAdviceSp.ShowRecords(this);
            }
            else if (ScName == "GSTOnlineReturns")
            {
                FrmCLS.FrmGSTOnlineReturnsSP.ShowRecords(this);
            }
            else if (ScName == "PurchaseBillCapitalGST")
            {
                FrmCLS.FrmPurchesBillEntryCapGSTSp.ShowRecords(this);
            }
            else if (ScName == "GeneralMaterialVsRequestIssue")
            {
                FrmCLS.FrmGeneralMaterialVsIssuesp.ShowRecords(this);
            }
            else if (ScName == "GeneralMaterialRequest")
            {
                FrmCLS.FrmGeneralMaterialReqsp.ShowRecords(this);

            }



            else if (ScName == "SCDcWithoutJobcard")
            {
                FrmCLS.FrmSubDcWithoutJobcardSp.ShowRecords(this);
            }
            else if (ScName == "GeneralMaterialIssue")
            {
                FrmCLS.FrmGeneralMaterialIssuesp.ShowRecords(this);
            }
            else if (ScName == "AdjusterDetails")
            {
                FrmCLS.FrmAdjusterDetailssp.ShowRecords(this);
            }
            else if (ScName == "ReworkMaterialIssue")
            {
                FrmCLS.FrmReworkMatIssuesp.ShowRecords(this);
            }
            else if (ScName == "Graph")
            {
                FrmCLS.FrmGraphicalRptsp.ShowRecords(this);
            }
            else if (ScName == "InvoiceAutoRpt")
            {
                FrmCLS.InvoiceAutoGenRptsp.ShowRecords(this);
            }
            else if (ScName == "CustReceiptRpt")
            {
                FrmCLS.CustReceiptRptsp.ShowRecords(this);

            }
            else if (ScName == "ProductRpt")
            {
                FrmCLS.ProductTypeSCReportsp.ShowRecords(this);
            }
            else if (ScName == "KanbanClose")
            {
                FrmCLS.KanbanCloseSp.ShowRecords(this);
            }
            else if (ScName == "SalProRpt")
            {
                FrmCLS.FrmPayElementMappingRptSP.ShowRecords(this);
            }
           else if (ScName == "SalProRpt1")
           {
               FrmCLS.SalaryProcessRptSp.ShowRecords(this);
           }
            else if (ScName == "SalesInvoiceRpt")
            {
                FrmCLS.SalesInvoiceReportsp.ShowRecords(this);
            }
            else if (ScName == "InvoiceAsnRpt")
            {
                FrmCLS.InvoiceAsnUploadsp.ShowRecords(this);

            }
            else if (ScName == "PurchaseBillEntryReport")
            {
                FrmCLS.FrmPurchaseBillEntryReportSp.ShowRecords(this);
            }
            else if (ScName == "TDSREPORT")
            {
                FrmCLS.frmTDSRptSp.ShowRecords(this);
            }
            else if (ScName == "ProductionEntry")
            {
                FrmCLS.FrmProductionEntryRptsp.ShowRecords(this);
            }
            else if (ScName == "PrdEntryZig")
            {
                FrmCLS.FrmProductionEntrysp.ShowRecords(this);

            }
            else if (ScName == "LoanCal")
            {
                FrmCLS.LoanCalculationSp.ShowRecords(this);
            }
            else if (ScName == "PurchaseRpt")
            {
                FrmCLS.PurchaseRegisterSp.ShowRecords(this);
            }
            else if (ScName == "ToolCard")
            {
                FrmCLS.FrmToolHistroyCardSp.ShowRecords(this);
            }

            else if (ScName == "GenMatReturn")
            {
                FrmCLS.FrmGeneralMatReturnsp.ShowRecords(this);
            }

            else if (ScName == "SalProCumRpt")
            {
                FrmCLS.SalaryProcessCumRptSp.ShowRecords(this);
            }
            else if (ScName == "GrnWiseStock")
            {
                FrmCLS.FrmGrnWiseStockNewsp.ShowRecords(this);
            }
            else if (ScName == "PartConversion")
            {
                FrmCLS.FrmPartConversionSp.ShowRecords(this);
            }
            else if (ScName == "HundiGRNPndRpt")
            {
                FrmCLS.FrmHundiGRNPendingReportsp.ShowRecords(this);
            }
            //else if (ScName == "MachineCard")
            //{
            //    FrmCLS.FrmMachineHistroyCardSp.ShowRecords(this);
            //}
            //if (ScName == "SalesSummaryy")
            //{
            //    FrmCLS.FrmSalesSummarySp.ShowRecords(this);
            //}
            else if (ScName == "InvoiceBillSystemRpt")
            {
                FrmCLS.InvoiceBillSystemReportsp.ShowRecords(this);
            }
            else if (ScName == "PartVsMachineMapp")
            {
                FrmCLS.FrmPartVsMachineMappingSp.ShowRecords(this);
            }
            else if (ScName == "CapacityPlan")
            {
                FrmCLS.FrmMachineCapacityPlanSp.ShowRecords(this);
            }
            else if (ScName == "MachineLoadAnalysis")
            {
                FrmCLS.FrmMachineLoadAnalysisSp.ShowRecords(this);
            }
            else if (ScName == "ProductionPlan")
            {
                FrmCLS.FrmProductionPlanSp.ShowRecords(this);
            }
            else if (ScName == "InvoiceItem")
            {
                FrmCLS.FrmInvoiceItemGraphSp.ShowRecords(this);
            }
            else if (ScName == "GRNTopPart")
            {
                FrmCLS.FrmGRNTopPartSP.ShowRecords(this);
            }
            else if (ScName == "ScrapRecon")
            {
                FrmCLS.FrmScrapStkReConcilationSp.ShowRecords(this);
            }
            else if (ScName == "NPDPrdEntry")
            {
                FrmCLS.FrmNPDPrdEntsp.ShowRecords(this);
            }
            else if (ScName == "PreDispatchInspection")
            {
                FrmCLS.FrmPreDispatchInspectionSp.ShowRecords(this);
            }
            else if (ScName == "ProductionSummary")
            {
                FrmCLS.FrmProductionSummaryRptSp.ShowRecords(this);
            }
            else if (ScName == "SalesSummary")
            {
                FrmCLS.FrmSalesSummaryReportSp.ShowRecords(this);
            }
            else if (ScName == "PurchaseSummaryRpt")
            {
                FrmCLS.FrmPurchaseSummaryReportSp.ShowRecords(this);
            }

            else if (ScName == "LeaveEnhancement")
            {
                FrmCLS.FrmLeaveEnhancementSp.ShowRecords(this);
            }
            else if (ScName == "ElectricItemCategory")
            {
                FrmCLS.ElectricItemCategorysp.ShowRecords(this);
            }
            else if (ScName == "ElectricalParameterType")
            {
                FrmCLS.ElectricalParameterTypesp.ShowRecords(this);
            }
            else if (ScName == "ElectricalItemsData")
            {
                FrmCLS.ElectricalItemsDatasp.ShowRecords(this);
            }
            else if (ScName == "Color")
            {
                FrmCLS.FrmColorSp.ShowRecords(this);
            }
            else if (ScName == "MaintenanceScheduleConfirmationReport")
            {
                FrmCLS.FrmMaintenanceScheduleConfirmationReportSp.ShowRecords(this);
            }
            else if (ScName == "BillTally")
            {
                FrmCLS.PurchaseBillTallysp.ShowRecords(this);
            }
            else if (ScName == "OTCalculationNew")
            {
                FrmCLS.FrmOTCalculationNewsp.ShowRecords(this);
            }

            else if (ScName == "Productionrevision")
            {
                FrmCLS.FrmProductionRevisionSp.ShowRecords(this);

            }
            else if (ScName == "TariffheadReport")
            {
                FrmCLS.FrmTariffHeadReportSp.ShowRecords(this);
            }
            else if (ScName == "ToolFamily")
            {
                FrmCLS.ToolFamilySp.ShowRecords(this);

            }

            else if (ScName == "FrmOEEReport")
            {
                FrmCLS.FrmOEEReportSp.ShowRecords(this);
            }
            else if (ScName == "InvoiceJobTrack")
            {
                FrmCLS.FrmInvoiceJobcardtrackRptSp.ShowRecords(this);
            }
            else if (ScName == "SubGroupCost")
            {
                FrmCLS.FrmSubGroupCostSP.ShowRecords(this);
            }
            else if (ScName == "MinStockRpt")
            {
                FrmCLS.FrmMinStockAlertRptsp.ShowRecords(this);
            }
            else if (ScName == "JobWiseStockRpt")
            {
                FrmCLS.FrmJobCardWiseStockRptSp.ShowRecords(this);
            }
            else if (ScName == "QualitySummaryRpt")
            {
                FrmCLS.FrmQualitySummaryRptSp.ShowRecords(this);
            }

            else if (ScName == "MainGroup")
            {
                FrmCLS.FrmMainGroupMasterCostSp.ShowRecords(this);
            }

            else if (ScName == "CashEntry")
            {
                FrmCLS.CashEntrySp.ShowRecords(this);
            }

            else if (ScName == "PartExpense")
            {
                FrmCLS.frmPartyExpensesUploadSp.ShowRecords(this);
            }

            else if (ScName == "OtherIncomeUp")
            {
                FrmCLS.OtherIncomeUploadSp.ShowRecords(this);
            }

            else if (ScName == "CustReturnUp")
            {
                FrmCLS.frmCustomerReturnUploadSp.ShowRecords(this);
            }

            else if (ScName == "Costhed")
            {
                FrmCLS.frmCostHeadSp.ShowRecords(this);
            }
            else if (ScName == "FlashSC")
            {
                FrmCLS.FrnFlashSCSp.ShowRecords(this);
            }

            else if (ScName == "Expense")
            {
                FrmCLS.ExpenseSp.ShowRecords(this);
            }

            else if (ScName == "RetDcGrnRpt")
            {
                FrmCLS.FrmRetDcGrnReportSp.ShowRecords(this);
            }
            else if (ScName == "RetDcSummReport")
            {
                FrmCLS.FrmReturableDCSummaryReportSp.ShowRecords(this);
            }
            else if (ScName == "GateOutPend")
            {
                FrmCLS.FrmGateOutwardPendRptSp.ShowRecords(this);
            }

            else if (ScName == "ArrearPcsRpt")
            {
                FrmCLS.ArrearPcsRptSp.ShowRecords(this);
            }

            else if (ScName == "InOutHist")
            {
                FrmCLS.FrmInwardOutwardHistorySp.ShowRecords(this);
            }
            else if (ScName == "FrmVendorReport")
            {
                FrmCLS.FrmVendorReportSp.ShowRecords(this);
            }
            else if (ScName == "workcenterstock")
            {
                FrmCLS.StockworkcenterSp.ShowRecords(this);
            }

            else if (ScName == "CustRecon")
            {
                FrmCLS.FrmCustStkReconSp.ShowRecords(this);

            }
            else if (ScName == "CustOpening")
            {
                FrmCLS.FrmCustStkOpeningSp.ShowRecords(this);
            }
            else if (ScName == "CustomerGRNSummaryReport")
            {
                FrmCLS.GRNSummaryReportSp.ShowRecords(this);
            }

            else if (ScName == "ToolMaster")
            {
                FrmCLS.FrmToolMastersp.ShowRecords(this);
            }

            else if (ScName == "GRNGateInwardPendingRpt")
            {
                FrmCLS.FrmGRNGateInwardPendRptsp.ShowRecords(this);
            }
            //else if (ScName == "LedgerMapping")
            //{
            //    FrmCLS.LedgerMappingSp.ShowRecords(this);
            //}
            else if (ScName == "FlowApproval")
            {
                FrmCLS.FrmFlowProcessApprovalSp.ShowRecords(this);
            }
            else if (ScName == "ShearingProductionEntryRpt")
            {
                FrmCLS.FrmShearingProductionRptsp.ShowRecords(this);
            }
            else if (ScName == "BomApproval")
            {
                FrmCLS.BOMApprovalSp.ShowRecords(this);
            }

            else if (ScName == "Popup")
            {
                FrmCLS.SFrmGSTPopUpSp.ShowRecords(this);
            }
            else if (ScName == "ItemApproval")
            {
                FrmCLS.FrmItemApprovalSp.ShowRecords(this);
            }

            else if (ScName == "SCApproval")
            {
                FrmCLS.FrmSubPricePanelApprovalSp.ShowRecords(this);
            }


            else if (ScName == "StockWeight")
            {
                FrmCLS.FrmStockValuationWeightSp.ShowRecords(this);
            }

            else if (ScName == "RMMAP")
            {
                FrmCLS.FrmRMMappingSp.ShowRecords(this);
            }
            else if (ScName == "MaterialConsRpt")
            {
                FrmCLS.MaterialConsumptionReportSp.ShowRecords(this);
            }
            else if (ScName == "PurchaseRevRpt")
            {
                FrmCLS.FrmPurchaseRevRptSp.ShowRecords(this);
            }

            else if (ScName == "BusinessVertical")
            {
                FrmCLS.FrmBusinessVerticalSp.ShowRecords(this);
            }

            else if (ScName == "OverAllItemStockTrack")
            {
                FrmCLS.FrmItemStockTrackingSp.ShowRecords(this);
            }
           else if (ScName == "OverAllItemStockTrack1")
           {
               FrmCLS.OverallTransactionItemwiseTrackingSp.ShowRecords(this);
           }
            else if (ScName == "EmployeeMasterReport")
            {
                FrmCLS.EmployeeReportSp.ShowRecords(this);
            }
            else if (ScName == "Jobcard Status")
            {
                FrmCLS.FrmJobCardStatusDetailsSp.ShowRecords(this);
            }
            else if (ScName == "AmortisationSummaryRpt")
            {
                FrmCLS.FrmAmortisationSummaryRptSp.ShowRecords(this);
            }

            else if (ScName == "GateInwardSummaryRpt")
            {
                FrmCLS.FrmGateInwardSummaryRptSp.ShowRecords(this);
            }

            else if (ScName == "GateOutwardRpt")
            {
                FrmCLS.GateOutwardRptSp.ShowRecords(this);
            }

            else if (ScName == "ProductCost")
            {
                FrmCLS.FrmProductCostSP.ShowRecords(this);
            }
            else if (ScName == "ShiftChangeMaster")
            {
                FrmCLS.ShiftChangeMasterSp.ShowRecords(this);
            }
            else if (ScName == "RotationalShiftReport")
            {
                FrmCLS.RotationalShiftReportSp.ShowRecords(this);
            }

            else if (ScName == "JobcardTransfer")
            {
                FrmCLS.JobcardTransfersp.ShowRecords(this);
            }
            else if (ScName == "CustSupply")
            {
                FrmCLS.FrmCustomerSuppliesSP.ShowRecords(this);
            }
            else if (ScName == "DespatchVsInvoice")
            {
                FrmCLS.FrmDespatchVsInvoiceSp.ShowRecords(this);
            }
            else if (ScName == "ProdRequest")
            {
                FrmCLS.FrmProductionRequestSp.ShowRecords(this);
            }
            else if (ScName == "ProductionGrn")
            {
                FrmCLS.FrmProductionGrnsp.ShowRecords(this);
            }
            else if (ScName == "frmToolSetup")
            {
                FrmCLS.frmToolSetupSp.ShowRecords(this);
            }
            else if (ScName == "RMOpen")
            {
                FrmCLS.RMMaterialOpeningQtySp.ShowRecords(this);
            }
            else if (ScName == "PrdFamily")
            {
                FrmCLS.FrmProductFamilyMasterSp.ShowRecords(this);
            }
            else if (ScName == "ScrapApp")
            {
                FrmCLS.FrmScrapAppsp.ShowRecords(this);
            }
            else if (ScName == "MatMas")
            {
                FrmCLS.MatMastSp.ShowRecords(this);
            }
            else if (ScName == "frmQuotationPreparation")
            {
                FrmCLS.FrmQuotationPreparationSp.ShowRecords(this);
            }
            else if (ScName == "CostOfPack")
            {
                FrmCLS.FrmCostofPackingSp.ShowRecords(this);
            }
            else if (ScName == "TransportCost")
            {
                FrmCLS.TransportCostSp.ShowRecords(this);
            }
            else if (ScName == "WorkCenter")
            {
                FrmCLS.FrmWorkCentersp.ShowRecords(this);
            }
            else if (ScName == "Work")
            {
                FrmCLS.WorkCentersp.ShowRecords(this);
            }
            else if (ScName == "OtherOpen")
            {
                FrmCLS.OtherMaterialOpeningQtySp.ShowRecords(this);
            }
            else if (ScName == "BillofProcess")
            {
                FrmCLS.BillOfProcessSp.ShowRecords(this);
            }
            else if (ScName == "RawMatStdPlanning")
            {
                FrmCLS.RawMaterialStdPlanningReportsp.ShowRecords(this);
            }
            //else if (ScName == "STInOutReport")
            //{
            //    FrmCLS.FrmSTInOutReportsp.ShowRecords(this);
            //}
            //else if (ScName == "ShearingLayout")
            //{
            //    FrmCLS.FrmShearingLayoutSp = (SWOT_MFG.FrmShearingLayout)Frm;
            //}

            else if (ScName == "ShearingLayout")
            {
                FrmCLS.FrmShearingLayoutSp.ShowRecords(this);

            }

            else if (ScName == "Stock Summary")
            {
                FrmCLS.FrmStockSummarySp.ShowRecords(this);

            }
            else if (ScName == "WarehouseMaster")
            {
                FrmCLS.FrmWareHousesp.ShowRecords(this);
            }
            else if (ScName == "Ware")
            {
                FrmCLS.Warehousesp.ShowRecords(this);
            }
            else if (ScName == "Stock value Summary")
            {
                FrmCLS.FrmStockValuationSp.ShowRecords(this);
            }
            else if (ScName == "Operation")
            {
                FrmCLS.FrmOperationSp.ShowRecords(this);
            }
            else if (ScName == "GateOutward")
            {
                FrmCLS.FrmGateOutwardSp.ShowRecords(this);
            }
            else if (ScName == "CaliEntryRpt")
            {
                FrmCLS.CaliEntryReportSp.ShowRecords(this);
            }
            else if (ScName == "JobCardPrd")
            {
                FrmCLS.FrmJobCardPrdSp.ShowRecords(this);
            }
            else if (ScName == "FGStockLedger")
            {
                FrmCLS.FrmFgStockLedgerSp.ShowRecords(this);
            }
            else if (ScName == "CustLedger")
            {
                FrmCLS.CustomerLedgerSp.ShowRecords(this);
            }
            else if (ScName == "CustGrnVsDcLedger")
            {
                FrmCLS.CustomerGrnVsDcLedgersp.ShowRecords(this);
            }
            else if (ScName == "ScrapLedger")
            {
                FrmCLS.ScrapLedgerSp.ShowRecords(this);
            }
            else if (ScName == "SaleClassfication")
            {
                FrmCLS.CustWoItemSp.ShowRecords(this);
            }
            else if (ScName == "IssueStkRecon")
            {
                FrmCLS.FrmIssueStkReconSp.ShowRecords(this);
            }
            else if (ScName == "ProductVsSCProcess")
            {
                FrmCLS.FrmProductVcScMappingSP.ShowRecords(this);
            }
            else if (ScName == "SpecialOperation")
            {
                FrmCLS.SpecialOperationSp.ShowRecords(this);
            }

                /*BUDGET*/
                    else if (ScName == "BudgetProposal")
            {
                FrmCLS.BudgetProposalSp.ShowRecords(this);
            }
            else if (ScName == "LedgerMapping")
            {
                FrmCLS.LedgerMappingSp.ShowRecords(this);
            }

               else if (ScName == "FrmEnquiry")
           {
               FrmCLS.FrmEnquirySp.ShowRecords(this);
           }
           else if (ScName == "Frmquotation")
           {
               FrmCLS.FrmquotationSp.ShowRecords(this);
           }
      
      




              // FrmCrimpmaster
        

        
                       /* NPD MASTER */

            #region NPD

            else if (ScName == "APQPMeasurableScreen")
            {
                FrmCLS.FrmAPQPMeasurablesSp.ShowRecords(this);
            }

            else if (ScName == "PackingEvaluation")
            {
                FrmCLS.FrmPackingEvaluationSp.ShowRecords(this);
            }
            else if (ScName == "MSA")
            {
                FrmCLS.FrmMSASp.ShowRecords(this);
            }
            else if (ScName == "AnalysisPlan")
            {
                FrmCLS.FrmMeasurementSysPlanSp.ShowRecords(this);
            }
           
            else if (ScName == "FMEA")
            {
                FrmCLS.FrmFMEASp.ShowRecords(this);
            }
            else if (ScName == "CharacteristicMatrix")
            {
                FrmCLS.FrmCharacteristicMatrixSp.ShowRecords(this);
            }
            else if (ScName == "ProcessFlowDiagram")
            {
                FrmCLS.FrmProcessNPDFlowChartSp.ShowRecords(this);
            }
            else if (ScName == "PackingStandard")
            {
                FrmCLS.FrmPackingStandardSp.ShowRecords(this);
            }
            else if (ScName == "NPDTeamFeasibilty")
            {
                FrmCLS.FrmNPDTeamFeasbilitySp.ShowRecords(this);
            }
            else if (ScName == "SpecialCharacteristics")
            {
                FrmCLS.FrmProcessSpecialCharSp.ShowRecords(this);
            }
            else if (ScName == "NETG")
            {
                FrmCLS.FrmNETGSp.ShowRecords(this);
            }
            else if (ScName == "FMEA")
            {
                FrmCLS.FrmFMEASp.ShowRecords(this);
            }
            else if (ScName == "CFT")
            {
                FrmCLS.FrmCFTSp.ShowRecords(this);
            }
            else if (ScName == "SpecialCharacteristics")
            {
                FrmCLS.FrmProcessSpecialCharSp.ShowRecords(this);
            }
            else if (ScName == "BOMD")
            {
                FrmCLS.FrmBillOfMaterialSp.ShowRecords(this);
            }
            else if (ScName == "NPDRiskAnalysis")
            {
                FrmCLS.FrmNPDRiskAnalysisSp.ShowRecords(this);
            }
            else if (ScName == "NPDProcessInput")
            {
                FrmCLS.FrmNPDProcessInputSp.ShowRecords(this);
            }
            else if (ScName == "FeasibilityReviewRep")
            {
                FrmCLS.FrmFeasibilityReviewRepSp.ShowRecords(this);
            }
            //else if (ScName == "NPDPartMasterNew")
            //{
            //    FrmCLS.FrmNPDPartMasterSp.ShowRecords(this);
            //}

            else if (ScName == "OrderReview")
            {
                FrmCLS.FrmOrderReviewCheckListSp.ShowRecords(this);
            }

            else if (ScName == "NPDModulePartMaster")
            {
                FrmCLS.FrmNPDModulePartMasterSp.ShowRecords(this);
            }

            #endregion NPD

            #region Hrms
                               /* Hrms MASTER */
                
   else if (ScName == "FrmCompanyProfile")
            {
                FrmCLS.FrmCompanyProfileSp.ShowRecords(this);
            }

 else if (ScName == "FrmInterviewFactors")
            {
                FrmCLS.FrmInterviewFactorsSp.ShowRecords(this);
            }
  else if (ScName == "TermsCondition")
            {
                FrmCLS.FrmTermsConditionSp.ShowRecords(this);
            }

   else if (ScName == "FrmIAppraisalFactors")
            {
                FrmCLS.FrmIAppraisalFactorsSp.ShowRecords(this);
            }
   else if (ScName == "FrmIAssesmentFactors")
            {
                FrmCLS.FrmIAssesmentFactorsSp.ShowRecords(this);
            }
  else if (ScName == "FrmIAssesmentConFactors")
            {
                FrmCLS.FrmIAssesmentConFactorsSp.ShowRecords(this);
            }
          
  else if (ScName == "FrmAssesmentConDetails")
            {
                FrmCLS.FrmAssesmentConDetailsSp.ShowRecords(this);
            }

  else if (ScName == "FrmQuestionaries")
            {
                FrmCLS.FrmQuestionariesSp.ShowRecords(this);
            }
                 
         
            /***** TRANSACTION ********/
            else if (ScName == "FrmCallLetter")
            {
                FrmCLS.FrmCallLetterSp.ShowRecords(this);
            }

            else if (ScName == "FrmInterviewProcess")
            {
                FrmCLS.FrmInterviewProcessSp.ShowRecords(this);
            }
            else if (ScName == "FrmOfferLetter")
            {
                FrmCLS.FrmOfferLetterSp.ShowRecords(this);
            }

            else if (ScName == "FrmJoining")
            {
                FrmCLS.FrmJoiningSp.ShowRecords(this);
            }
            else if (ScName == "Frmconfirmation")
            {
                FrmCLS.FrmconfirmationSp.ShowRecords(this);
            }
            else if (ScName == "FrmInduction")
            {
                FrmCLS.FrmInductionSp.ShowRecords(this);
            }

            else if (ScName == "FrmPerformance")
            {
                FrmCLS.FrmPerformanceSp.ShowRecords(this);
            }
            else if (ScName == "FrmService")
            {
                FrmCLS.FrmServiceSp.ShowRecords(this);
            }
            else if (ScName == "PurIndentVsPoReport")
            {
                FrmCLS.FrmPurIndentVsPoReportSp.ShowRecords(this);
            }

          

          #endregion

            #region Payroll

            /***** MASTER ********/
            else if (ScName == "InOutDetails")
            {
                FrmCLS.FrmInOutDetailssp.ShowRecords(this);
            }
            else if (ScName == "DepartmentMaster")
            {
                FrmCLS.FrmDepartmentsp.ShowRecords(this);
            }

            else if (ScName == "RuleEngine")
            {
                FrmCLS.FrmRuleEngineSp.ShowRecords(this);
            }
            else if (ScName == "OTAllocationRpt")
            {
                FrmCLS.OTAllocationRptSp.ShowRecords(this);
            }
            else if (ScName == "OTCONFIRMATION")
            {
                FrmCLS.FrmOTConfirmationsp.ShowRecords(this);
            }
            else if (ScName == "OTCALCULATION")
            {
                FrmCLS.FrmOTCalculationsp.ShowRecords(this);
            }
            else if (ScName == "Estimation")
            {
                FrmCLS.FrmOTEstimationsp.ShowRecords(this);
            }
            //else if (ScName == "VppEligiable")
            //{
            //    FrmCLS.FrmVppPayapleSp.ShowRecords(this);
            //}

            else if (ScName == "LoanOutStandRpt")
            {
                FrmCLS.FrmLoanOutStandRptSp.ShowRecords(this);
            }
            else if (ScName == "ContractWorker")
            {
                FrmCLS.FrmContractWorkersp.ShowRecords(this);
            }
            else if (ScName == "LTAReimbruse")
            {
                FrmCLS.FrmLTAReimbrusementsp.ShowRecords(this);
            }

            else if (ScName == "EsiRpt")
            {
                FrmCLS.FrmEsiRptSp.ShowRecords(this);
            }
            else if (ScName == "PunchReport")
            {
                FrmCLS.PunchReportSp.ShowRecords(this);
            }
            else if (ScName == "DesignationMaster")
            {
                FrmCLS.FrmDesignationsp.ShowRecords(this);
            }
            else if (ScName == "Allocation")
            {
                FrmCLS.FrmOTAllocationsp.ShowRecords(this);
            }
            else if (ScName == "GradeMaster")
            {
                FrmCLS.FrmGradeMasterSp.ShowRecords(this);
            }
            else if (ScName == "EmployeeType")
            {
                FrmCLS.FrmEmployeeTypeSp.ShowRecords(this);
            }
            else if (ScName == "Bonus")
            {
                FrmCLS.FrmBonussp.ShowRecords(this);
            }
            else if (ScName == "EmployeeCategory")
            {
                FrmCLS.FrmEmployeeCategorySp.ShowRecords(this);
            }
            else if (ScName == "MobileDeDuction")
            {
                FrmCLS.FrmMobileDeductionSp.ShowRecords(this);
            }
            else if (ScName == "BataUpdation")
            {
                FrmCLS.FrmBataUpdationsSp.ShowRecords(this);
            }


            else if (ScName == "Division")
            {
                FrmCLS.FrmDivisionSp.ShowRecords(this);
            }

            else if (ScName == "EmployeeMaster")
            {
                FrmCLS.FrmEmployeesp.ShowRecords(this);
            }



            else if (ScName == "CalenderYear")
            {
                FrmCLS.FrmNonWorkingSaturdaysp.ShowRecords(this);
            }
            else if (ScName == "LeaveCalenderYear")
            {
                FrmCLS.FrmLeaveCalendersp.ShowRecords(this);
            }
            else if (ScName == "ApprovalMaster")
            {
                FrmCLS.FrmApprovalMastersp.ShowRecords(this);
            }
            else if (ScName == "PayElementMaster")
            {
                FrmCLS.FrmPayElementsp.ShowRecords(this);
            }
            else if (ScName == "PaySlipOrder")
            {
                FrmCLS.FrmPaySlipOrdersp.ShowRecords(this);
            }
            else if (ScName == "PayElementCalc")
            {
                FrmCLS.FrmElementCalcFixsp.ShowRecords(this);
            }
            else if (ScName == "LeaveOpening")
            {
                FrmCLS.FrmLeaveOpeningsp.ShowRecords(this);
            }
            else if (ScName == "LoginEmployeeMaster")
            {
                FrmCLS.FrmLogEmployeesp.ShowRecords(this);
            }
            else if (ScName == "Shift")
            {
                FrmCLS.FrmShiftsp.ShowRecords(this);
            }


            else if (ScName == "ElementCondition")
            {
                FrmCLS.FrmElementConditionSp.ShowRecords(this);
            }


            else if (ScName == "MobileDetails")
            {
                FrmCLS.FrmMobileDetailsSp.ShowRecords(this);
            }

            else if (ScName == "EmpLocMap")
            {
                FrmCLS.FrmEmpLocMapSp.ShowRecords(this);
            }

            /***** TRANSACTION ********/
            else if (ScName == "AttendanceChange")
            {
                FrmCLS.AttendanceChangesp.ShowRecords(this);
            }
            else if (ScName == "RotationalShiftChange")
            {
                FrmCLS.RotationalShiftChangesp.ShowRecords(this);
            }
            else if (ScName == "SalaryManualAmount")
            {
                FrmCLS.FrmSalaryManualAmountSp.ShowRecords(this);
            }
            else if (ScName == "PayElementMap")
            {
                FrmCLS.FrmPayElementMappsp.ShowRecords(this);
            }
            //else if (ScName == "LeaveRequest")
            //{
            //    FrmCLS.FrmLeaveRequestsp.ShowRecords(this);
            //}
            else if (ScName == "LoanRequest")
            {
                FrmCLS.FrmLoanRequestsp.ShowRecords(this);
            }
            else if (ScName == "LoanApproval")
            {
                FrmCLS.FrmLoanApprovalsp.ShowRecords(this);
            }
            else if (ScName == "ResignationForm")
            {
                FrmCLS.FrmResignationFormsp.ShowRecords(this);
            }
            else if (ScName == "OTForm")
            {
                FrmCLS.FrmOverTimeRequestsp.ShowRecords(this);
            }
            else if (ScName == "PermissionForm")
            {
                FrmCLS.FrmPermissionRequestsp.ShowRecords(this);
            }
            else if (ScName == "UserAccount")
            {
                FrmCLS.FrmCreateAccountsp.ShowRecords(this);
            }
            else if (ScName == "EmpPayEleMap")
            {
                FrmCLS.FrmEmpPayEleMapsp.ShowRecords(this);
            }
            else if (ScName == "LoanSplitUp")
            {
                FrmCLS.FrmLoanSplitUpsp.ShowRecords(this);
            }
            else if (ScName == "PaySlip")
            {
                FrmCLS.FrmPaySlipsp.ShowRecords(this);
            }
            else if (ScName == "AttendanceEntry")
            {
                FrmCLS.FrmAttendanceEntryMainsp.ShowRecords(this);
            }
            else if (ScName == "Attendance")
            {
                FrmCLS.FrmAttendancesp.ShowRecords(this);
            }

            else if (ScName == "LoanExemption")
            {
                FrmCLS.FrmLoanExemptionsp.ShowRecords(this);
            }

           else if (ScName == "LeaveRequestEmp")
            {
                FrmCLS.FrmLeaveRequestEmpSp.ShowRecords(this);
            }
            else if (ScName == "LeaveRequestApproval")
            {
                FrmCLS.FrmLeaveRequestApprovalSp.ShowRecords(this);

            }
            else if (ScName == "PermissionRequestApprovalEmp")
            {
                FrmCLS.FrmPermissionApprovalSp.ShowRecords(this);

            }
            else if (ScName == "PermissionRequestEmp")
            {
                FrmCLS.FrmPermissionRequestEmpsp.ShowRecords(this);
            }
            else if (ScName == "PFRpt")
            {
                FrmCLS.FrmPFRptSp.ShowRecords(this);
            }

            else if (ScName == "Reimbruse")
            {
                FrmCLS.FRmReimbrusementsp.ShowRecords(this);
            }
            else if (ScName == "PFRpt")
            {
                FrmCLS.FrmPFRptSp.ShowRecords(this);
            }
            else if (ScName == "SalProRpt")
            {
                FrmCLS.SalaryProcessRptSp.ShowRecords(this);
            }

            else if (ScName == "FandF")
            {
                FrmCLS.FrmFandFSettsp.ShowRecords(this);
            }

            else if (ScName == "ResignationApproval")
            {
                FrmCLS.FrmResignationApprovalsp.ShowRecords(this);
            }


            else if (ScName == "Laber")
            {
                FrmCLS.FrmLWFsp.ShowRecords(this);
            }
            else if (ScName == "TimingPlan")
            {
                FrmCLS.FrmTimingPlanSp.ShowRecords(this);
            }
            #endregion
         
            #region Purchase

            /***** MASTER ********/
            //else if (ScName == "Vendor")
            //{
            //    FrmCLS.FrmVendorsp.ShowRecords(this);
            //}
            //else if (ScName == "SupQuptComp")
            //{
            //    FrmCLS.FrmSuppQuotComparSp.ShowRecords(this);
            //}
            //else if (ScName == "SubOper")
            //{
            //    FrmCLS.FrmSubconOprMapSp.ShowRecords(this);
            //}
        //---------
            //else if (ScName == "ClassMaster")
            //{
            //    FrmCLS.FrmClasssp.ShowRecords(this);
            //}
        //------------



            //else if (ScName == "Item")
            //{
            //    FrmCLS.FrmItemDetailssp.ShowRecords(this);

            //}
            //else if (ScName == "Service")
            //{
            //    FrmCLS.FrmServiceMasterSp.ShowRecords(this);
            //}

  
            else if (ScName == "MFGLocation")
            {
                FrmCLS.FrmMFGLocationSp.ShowRecords(this);
            }
            else if (ScName == "BOM")
            {
                FrmCLS.FrmBomSp.ShowRecords(this);
            }

            else if (ScName == "BOM1")
            {
                FrmCLS.FrmBom1Sp.ShowRecords(this);
            }
  
    
            //else if (ScName == "ItemDetails")
            //{
            //    FrmCLS.FrmItemDetailssp.ShowRecords(this);
            //}
            //else if (ScName == "SubGroupMaster")
            //{
            //    FrmCLS.FrmSubGroupMasterSp.ShowRecords(this);
            //}

       //else if (ScName == "MainGroupMaster")
            //{
            //    FrmCLS.FrmMainGroupMasterSp.ShowRecords(this);
            //}
      

            else if (ScName == "OpeningStock")
            {
                FrmCLS.FrmStockopeningSp.ShowRecords(this);
            }
    
            //else if (ScName == "ServicePo")
            //{
            //    FrmCLS.FrmServicePosp.ShowRecords(this);
            //}

            //else if (ScName == "GroupMaster")
            //{
            //    FrmCLS.FrmGroupMasterSp.ShowRecords(this);
            //}

            else if (ScName == "CategoryMaster")
            {
                FrmCLS.FrmCategoryMasterSp.ShowRecords(this);
            }
    


            //else if (ScName == "SupMat")
            //{
            //    FrmCLS.FrmVendorItemMapsp.ShowRecords(this);
            //}

            //else if (ScName == "ItemConversionMapping")
            //{
            //    FrmCLS.FrmItemConversionMapSp.ShowRecords(this);
            //}

            // /***** TRANSACTION ********/

            //else if (ScName == "POSupplier")
            //{
            //    FrmCLS.FrmPOSuppliersp.ShowRecords(this);
            //}
            //else if (ScName == "Purchase")
            //{
            //    FrmCLS.FrmPurIndentsp.ShowRecords(this);
            //}

            //else if (ScName == "SCPo")
            //{
            //    FrmCLS.FrmSCPOSp.ShowRecords(this);
            //}

            //else if (ScName == "SupEnquiry")
            //{
            //    FrmCLS.FrmSupEnqsp.ShowRecords(this);
            //}
            //else if (ScName == "SupplierQuotation")
            //{
            //    FrmCLS.FrmSupQuotsp.ShowRecords(this);
            //}
            //else if (ScName == "SuppPOAmd")
            //{
            //    FrmCLS.FrmSuppPOAmdsp.ShowRecords(this);
            //}

            //else if (ScName == "SupSch")
            //{
            //    FrmCLS.FrmSupSchSp.ShowRecords(this);
            //}

            //else if (ScName == "SupSchPoAmd")
            //{
            //    FrmCLS.FrmSupSchPOAmdSp.ShowRecords(this);
            //}

            //else if (ScName == "SubPoSch")
            //{
            //    FrmCLS.FrmSubConPoSchSp.ShowRecords(this);
            //}

            #endregion

            #region Reports(Purchase)
   

            else if (ScName == "PoSummRpt")
            {
                FrmCLS.FrmPoSummaryRptSp.ShowRecords(this);
            }
            else if (ScName == "MRP")
            {
                FrmCLS.FrmMRPSp.ShowRecords(this);
            }
            #endregion

            #region Accounts

            /***** MASTER ********/
            else if (ScName == "AccountMaster")
            {
                FrmCLS.FrmAccountMasterSp.ShowRecords(this);
            }

            else if (ScName == "CheckRelease")
            {
                FrmCLS.CheckReleaseSp.ShowRecords(this);
            }


            else if (ScName == "AssetDetails")
            {
                FrmCLS.AssetDetailsp.ShowRecords(this);
            }

            else if (ScName == "DepitNotePending")
            {
                FrmCLS.FrmDebitNotePendSp.ShowRecords(this);
            }

            else if (ScName == "BRSReport")
            {
                FrmCLS.FrmBRSReportSp.ShowRecords(this);
            }
            else if (ScName == "LedgerRpt")
            {
                FrmCLS.FrmLedgerSp.ShowRecords(this);
            }
            else if (ScName == "DiscountMaster")
            {
                FrmCLS.FrmDiscountMasterSp.ShowRecords(this);
            }
            else if (ScName == "TDS")
            {
                FrmCLS.FrmTDSCategorysp.ShowRecords(this);
            }
            else if (ScName == "CustomerReceivable")
            {
                FrmCLS.FrmCustomerReceivableSp.ShowRecords(this);
            }
            else if (ScName == "SupplierPayable")
            {
                FrmCLS.FrmSupplierPayableSp.ShowRecords(this);
            }
            else if (ScName == "ClosingStock")
            {
                FrmCLS.FrmClosingStockSp.ShowRecords(this);
            }
            else if (ScName == "DayBook")
            {
                FrmCLS.FrmDayBookSp.ShowRecords(this);
            }
            else if (ScName == "BRSOpen")
            {
                FrmCLS.FrmBRSOpensp.ShowRecords(this);
            }
            else if (ScName == "TDSMaster")
            {
                FrmCLS.FrmTDSsp.ShowRecords(this);
            }
            else if (ScName == "TaxMaster")
            {
                FrmCLS.FrmTaxMasterSp.ShowRecords(this);
            }
            else if (ScName == "Location")
            {
                FrmCLS.FrmLocationSp.ShowRecords(this);
            }
            else if (ScName == "TaxGroup")
            {
                FrmCLS.FrmTaxGroupsp.ShowRecords(this);
            }
            else if (ScName == "ExpenseJournal")
            {
                FrmCLS.FrmExpenseJournalSp.ShowRecords(this);
            }
            else if (ScName == "ExpenseJournalGST")
            {
                FrmCLS.FrmExpenseJournalGSTsp.ShowRecords(this);
            }
            else if (ScName == "SerTaxAbtement")
            {
                FrmCLS.FrmServiceTaxAbatementsp.ShowRecords(this);
            }
            else if (ScName == "GroupHeader")
            {
                FrmCLS.GroupHeaderSp.ShowRecords(this);
            }
            else if (ScName == "CostCategory")
            {
                FrmCLS.FrmCostCategorySp.ShowRecords(this);
            }
            else if (ScName == "AccountCategory")
            {
                FrmCLS.AccountCategorySp.ShowRecords(this);
            }
            else if (ScName == "SubGroup")
            {
                FrmCLS.FrmSubGroupSp.ShowRecords(this);
            }
            else if (ScName == "Cash")
            {
                FrmCLS.FrmCashBankSp.ShowRecords(this);
            }
            else if (ScName == "ChangeSubGroup")
            {
                FrmCLS.FrmChangeSubGroupSp.ShowRecords(this);
            }
            else if (ScName == "BankMaster")
            {
                FrmCLS.FrmBankAccountsp.ShowRecords(this);
            }
            else if (ScName == "DepreciationMap")
            {
                FrmCLS.FrmDepreciationMapsp.ShowRecords(this);
            }
            else if (ScName == "State")
            {
                FrmCLS.FrmStatesp.ShowRecords(this);
            }
            else if (ScName == "SubCostCategory")
            {
                FrmCLS.FrmSubCategorysp.ShowRecords(this);
            }
            /***** TRANSACTION ********/
            else if (ScName == "EmployeeIT")
            {
                FrmCLS.FrmEmployeeITDetailssp.ShowRecords(this);
            }
            else if (ScName == "SystemJV")
            {
                FrmCLS.FrmSystemJVSp.ShowRecords(this);
            }

            else if (ScName == "FinalSettlement")
            {
                FrmCLS.FrmFinalSettlementsp.ShowRecords(this);
            }
            else if (ScName == "CustomerReceipt")
            {
                FrmCLS.FrmCustomerReceiptSp.ShowRecords(this);
            }
            else if (ScName == "BankReceipt")
            {
                FrmCLS.FrmBankReceiptSp.ShowRecords(this);
            }
            else if (ScName == "CashReceipts")
            {
                FrmCLS.FrmCashReceiptssp.ShowRecords(this);
            }
            else if (ScName == "PurchaseBill")
            {
                FrmCLS.FrmPurchesBillEntrysp.ShowRecords(this);
            }
            else if (ScName == "PurchaseBillGST")
            {
                FrmCLS.FrmPurchesBillEntryGSTsp.ShowRecords(this);
            }

            else if (ScName == "PurchaseBillImport")
            {
                FrmCLS.FrmImportPurchaseBillCls.ShowRecords(this);
            }

            else if (ScName == "PurchaseBillImportGST")
            {
                FrmCLS.FrmImportPurchaseBillGSTCls.ShowRecords(this);
            }

            else if (ScName == "PurchaseBillCapital")
            {
                FrmCLS.FrmPurchesBillEntryCapsp.ShowRecords(this);
            }

            else if (ScName == "CashPayments")
            {
                FrmCLS.FrmCashPaymentssp.ShowRecords(this);
            }
            //else if (ScName == "CashPaymentsLoan")
            //{
            //    FrmCLS.FrmCashPaymentsLoansp.ShowRecords(this);
            //}
            else if (ScName == "CreditNote")
            {
                FrmCLS.FrmCreditNotesp.ShowRecords(this);
            }
            else if (ScName == "DebitNote")
            {
                FrmCLS.FrmDebitNotesp.ShowRecords(this);
            }
            else if (ScName == "SupplierPayment")
            {
                FrmCLS.FrmSupplierPaymentsp.ShowRecords(this);
            }
            else if (ScName == "Journal")
            {
                FrmCLS.FrmJournalsp.ShowRecords(this);
            }

            else if (ScName == "GeneralJournal")
            {
                FrmCLS.FrmGenJournalSp.ShowRecords(this);
            }
            else if (ScName == "ContraEntry")
            {
                FrmCLS.FrmContraEntrysp.ShowRecords(this);
            }
            else if (ScName == "AccountLedger")
            {
                FrmCLS.FrmAccountLedgersp.ShowRecords(this);
            }
            else if (ScName == "BankPayments")
            {
                FrmCLS.FrmBankPaymentssp.ShowRecords(this);
            }
            //else if (ScName == "BankPaymentsLaon")
            //{
            //    FrmCLS.FrmBankPaymentsLoansp.ShowRecords(this);
            //}
            else if (ScName == "Reconciliation")
            {
                FrmCLS.FrmReconciliationSp.ShowRecords(this);
            }
            else if (ScName == "MISExpenses")
            {
                FrmCLS.FrmMISExpensesSp.ShowRecords(this);
            }
            else if (ScName == "MISBRS")
            {
                FrmCLS.FrmMISBRSsp.ShowRecords(this);
            }
            else if (ScName == "TDSPaymentVoucher")
            {
                FrmCLS.FrmTdsPaymentVouchersp.ShowRecords(this);
            }
            else if (ScName == "CheckBookDetails")
            {
                FrmCLS.FrmCheckBookDetailssp.ShowRecords(this);
            }
            else if (ScName == "Interest")
            {
                FrmCLS.FrmBankintcalcsp.ShowRecords(this);
            }
            else if (ScName == "SupplierPay")
            {
                FrmCLS.FrmSupplierPaymentAdvisesp.ShowRecords(this);
            }
            //else if (ScName == "VAT")
            //{
            //    FrmCLS.FrmVatArrivalsp.ShowRecords(this);
            //}
            else if (ScName == "EmployeeIncomeTax")
            {
                FrmCLS.FrmEmployeeIncomeTaxsp.ShowRecords(this);
            }
            #endregion

            #region Sales

            /***** MASTER ********/
            else if (ScName == "RotationalShift")
            {
                FrmCLS.RotationalShiftSp.ShowRecords(this);
            }
            else if (ScName == "Custom")
            {
                FrmCLS.FrmCustomersp.ShowRecords(this);
            }

            else if (ScName == "WOInvPndRpt")
            {
                FrmCLS.FrmWOInvPndRptSp.ShowRecords(this);
            }
            else if (ScName == "InvoiceRptNew")
            {
                FrmCLS.InvoiceReportNewSp.ShowRecords(this);
            }

            else if (ScName == "WorkOrderRpt")
            {
                FrmCLS.WorkOrderRptSp.ShowRecords(this);
            }
            else if (ScName == "SchDesRpt")
            {
                FrmCLS.FrmSchDesRptSp.ShowRecords(this);
            }

            else if (ScName == "ChainStoreAnalysis")
            {
                FrmCLS.FrmChainStroeAnalysisReportSp.ShowRecords(this);
            }

            else if (ScName == "SalesRegisterRpt")
            {
                FrmCLS.SalesRegisterSp.ShowRecords(this);
            }


            //else if (ScName == "ServiceCallRegister")
            //{
            //    FrmCLS.FrmServiceCallRegisterSp.ShowRecords(this);
            //}

            else if (ScName == "MCSprint")
            {
                FrmCLS.frmMCSprintSp.ShowRecords(this);
            }

            else if (ScName == "Distributor")
            {
                FrmCLS.FrmDistributorsp.ShowRecords(this);
            }

            else if (ScName == "Scheme")
            {
                FrmCLS.FrmSchemeConsumersp.ShowRecords(this);
            }

            if (ScName == "BankSales")
            {
                FrmCLS.FrmBankAccountSalesSp.ShowRecords(this);
            }
            else if (ScName == "CurrencyMaster")
            {
                FrmCLS.FrmCurrencysp.ShowRecords(this);
            }
            else if (ScName == "UOMMaster")
            {
                FrmCLS.FrmUOMsp.ShowRecords(this);
            }

            else if (ScName == "JcCalendar")
            {
                FrmCLS.FrmJcCalendarsp.ShowRecords(this);
            }


            else if (ScName == "Product")
            {
                FrmCLS.FrmProductDetailssp.ShowRecords(this);
            }
            else if (ScName == "AreaMaster")
            {
                FrmCLS.FrmAreaMastersp.ShowRecords(this);
            }
            else if (ScName == "FieldForce")
            {
                FrmCLS.FrmFieldForceSp.ShowRecords(this);
            }

            //else if (ScName == "CustCheque")
            //{
            //    FrmCLS.CustomerChequeDetailsSp.ShowRecords(this);
            //}

             /***** TRANSACTION ********/

            //else if (ScName == "CustWo")
            //{
            //    FrmCLS.FrmCustPosp.ShowRecords(this);
            //}

            else if (ScName == "SalesRetInsp")
            {
                FrmCLS.FrmSalesReturnInspSp.ShowRecords(this);
            }

            //else if (ScName == "Invoice")
            //{
            //    FrmCLS.frmInvoicesp.ShowRecords(this);
            //}

            //else if (ScName == "PricePanel")
            //{
            //    FrmCLS.FrmPricePanelSp.ShowRecords(this);
            //}

            else if (ScName == "SalesReturn")
            {
                FrmCLS.FrmSalesReturnSp.ShowRecords(this);
            }
            else if (ScName == "SalesReturnGST")
            {
                FrmCLS.FrmSalesReturnGSTsp.ShowRecords(this);
            }
            else if (ScName == "ExportInvoice")
            {
                FrmCLS.FrmExportInvoicesp.ShowRecords(this);
            }
            else if (ScName == "ARE1")
            {
                FrmCLS.FrmARE1sp.ShowRecords(this);
            }
            else if (ScName == "CT3Entry")
            {
                FrmCLS.FrmCT3Entrysp.ShowRecords(this);
            }

            #endregion

            #region Reports(Sales)
            else if (ScName == "InvoiceRpt")
            {
                FrmCLS.InvoiceReportsp.ShowRecords(this);
            }


            if (ScName == "DespatchDetails")
            {
                FrmCLS.FrmDispatchReportSp.ShowRecords(this);
            }
            else if (ScName == "FGStock")
            {
                FrmCLS.FrmFGListRptSp.ShowRecords(this);
            }

            else if (ScName == "StickerConfig")
            {
                FrmCLS.FrmStickerConfigSp.ShowRecords(this);
            }

            else if (ScName == "PurchaseBillPend")
            {
                FrmCLS.FrmPurchasBillPendSp.ShowRecords(this);
            }


            else if (ScName == "EnqQuotpnd")
            {
                FrmCLS.EnquiryQuotPndRptSp.ShowRecords(this);
            }
            else if (ScName == "CustomerVsMonth")
            {
                FrmCLS.CustomerVsMonthSp.ShowRecords(this);
            }
            else if (ScName == "PartSalesRpt")
            {
                FrmCLS.FrmPartSalesRptsp.ShowRecords(this);
            }
            else if (ScName == "HundiGRNRpt")
            {
                FrmCLS.FrmHundiGRNReportSp.ShowRecords(this);
            }
            #endregion

            #region Store

            else if (ScName == "OpenJob")
            {
                FrmCLS.FrmOpenJobSp.ShowRecords(this);
            }

            else if (ScName == "StockOutward")
            {
                FrmCLS.FrmStockOutwardsp.ShowRecords(this);
            }

            else if (ScName == "STInwardNote")
            {
                FrmCLS.FrmSTInwardNoteSp.ShowRecords(this);
            }

            else if (ScName == "ItemReconv")
            {
                FrmCLS.FrmItemStkReConcilationSp.ShowRecords(this);
            }

            else if (ScName == "FinalRecon")
            {
                FrmCLS.FrmFinalStockReconSp.ShowRecords(this);
            }

            else if (ScName == "StockJournal")
            {
                FrmCLS.FrmStockJournalSp.ShowRecords(this);
            }

            else if (ScName == "PartRecon")
            {
                FrmCLS.FrmPartStkReConcilationSp.ShowRecords(this);
            }
            else if (ScName == "SCOpenStk")
            {
                FrmCLS.FrmSCOpenStockSp.ShowRecords(this);
            }
            else if (ScName == "SCRecon")
            {
                FrmCLS.frmScReconSp.ShowRecords(this);
            }

            else if (ScName == "SCGRNSUM")
            {
                FrmCLS.FrmSCGRNSummaryRptSp.ShowRecords(this);
            }
            else if (ScName == "GoodsReceipt(Customer)")
            {
                FrmCLS.FrmCustGrnSp.ShowRecords(this);
            }
            else if (ScName == "GoodsReceipt(Supplier)")
            {
                FrmCLS.FrmSupGrnSp.ShowRecords(this);
            }
            else if (ScName == "OverAllStock")
            {
                FrmCLS.FrmOverAllStockDetailsSp.ShowRecords(this);
            }
            else if (ScName == "GMI")
            {
                FrmCLS.FrmGenMatIssSp.ShowRecords(this);
            }
            else if (ScName == "DMI")
            {
                FrmCLS.FrmDisAssemblyIssueSp.ShowRecords(this);
            }

            else if (ScName == "StoreInward")
            {
                FrmCLS.FrmStoreInwardSp.ShowRecords(this);
            }

            else if (ScName == "Returnable Grn")
            {
                FrmCLS.frmRetGrnSp.ShowRecords(this);
            }

            else if (ScName == "Returnable Dc")
            {
                FrmCLS.frmRetDcSp.ShowRecords(this);
            }

            //else if (ScName == "MaterialIssue")
            //{
            //    FrmCLS.FrmMatIssueSp.ShowRecords(this);
            //}

            else if (ScName == "SCGrn")
            {
                FrmCLS.FrmSCGrnSp.ShowRecords(this);
            }



            else if (ScName == "JobOrder")
            {
                FrmCLS.FrmJobOrderSp.ShowRecords(this);
            }
            else if (ScName == "GateInward")
            {
                FrmCLS.FrmGateInwardSp.ShowRecords(this);
            }

            else if (ScName == "JobCard")
            {
                FrmCLS.FrmJobCardSp.ShowRecords(this);
            }
            else if (ScName == "MatReq")
            {
                FrmCLS.FrmMatReqSp.ShowRecords(this);
            }
            else if (ScName == "DisAssembleMatReq")
            {
                FrmCLS.FrmDisAssembleRequestSp.ShowRecords(this);
            }

            else if (ScName == "MatReturn")
            {
                FrmCLS.FrmMatReturnSP.ShowRecords(this);
            }

            else if (ScName == "Inward")
            {
                FrmCLS.FrmInwardNoteSp.ShowRecords(this);
            }
            else if (ScName == "Tariff")
            {
                FrmCLS.FrmTariffSp.ShowRecords(this);
            }
            else if (ScName == "StockStatement")
            {
                FrmCLS.FrmStockStatementSp.ShowRecords(this);
            }
            else if (ScName == "SCDCVsGRNReport")
            {
                FrmCLS.FrmSCDCVsGRNReportSp.ShowRecords(this);
            }

            #endregion

            #region Reports(Stores)
            else if (ScName == "GrnPend")
            {
                FrmCLS.FrmGrnPendingDetailsSp.ShowRecords(this);
            }

            else if (ScName == "SCLedger")
            {
                FrmCLS.FrmSCLedgerCls.ShowRecords(this);
            }

            else if (ScName == "IssueStock")
            {
                FrmCLS.FrmItemIssueStkDetSp.ShowRecords(this);
            }


            else if (ScName == "FGLedger")
            {
                FrmCLS.FrmFgLedgerSp.ShowRecords(this);
            }

            else if (ScName == "StockLedger")
            {
                FrmCLS.FrmStockLedgerDetailsSp.ShowRecords(this);
            }

            else if (ScName == "ItemStockTrns")
            {
                FrmCLS.FrmItemStockTrnsSp.ShowRecords(this);
            }

            else if (ScName == "SCDCSumRpt")
            {
                FrmCLS.FrmSCDCSummaryRptSp.ShowRecords(this);
            }

            else if (ScName == "PoVsGrnpend")
            {
                FrmCLS.FrmPoVsGRNPendDetailsSp.ShowRecords(this);
            }
            else if (ScName == "JobcardTrace")
            {
                FrmCLS.JobcardTraceabilitySp.ShowRecords(this);
            }
            else if (ScName == "RejStock")
            {
                FrmCLS.FrmStockDetailsSp.ShowRecords(this);
            }

            else if (ScName == "ScGrnPndRpt")
            {
                FrmCLS.SubContractorGrnPendSp.ShowRecords(this);
            }

            if (ScName == "MatReqVsIssue")
            {
                FrmCLS.FrmMatReqVsIssueSp.ShowRecords(this);
            }
            else if (ScName == "GRNsummary")
            {
                FrmCLS.FrmGRNSummarySp.ShowRecords(this);
            }
            else if (ScName == "SCDCPndRpt")
            {
                FrmCLS.FrmSCDCPendingReportSp.ShowRecords(this);
            }
            else if (ScName == "STInOutReport")
            {
                FrmCLS.FrmSTInOutReportSp.ShowRecords(this);
            }
            #endregion

            #region Production

            else if (ScName == "RetStore")
            {
                FrmCLS.FrmReturnToStoresp.ShowRecords(this);
            }
            else if (ScName == "SlNoAllocation")
            {
                FrmCLS.FrmSlNoAllocationSp.ShowRecords(this);
            }
            else if (ScName == "Mould")
            {
                FrmCLS.FrmMouldsp.ShowRecords(this);
            }
            else if (ScName == "Flow")
            {
                FrmCLS.frmFlowProcesssp.ShowRecords(this);
            }
            else if (ScName == "ShearingProdEntry")
            {
                FrmCLS.FrmShearingProdEntrySp.ShowRecords(this);
            }
            //else if (ScName == "PrdEntry")
            //{
            //    FrmCLS.FrmPrdEntsp.ShowRecords(this);
            //}
            else if (ScName == "ReworkEnt")
            {
                FrmCLS.FrmRwPrdEntsp.ShowRecords(this);
            }
            //else if (ScName == "ShearingReq")
            //{
            //    FrmCLS.FrmShearingRequestsp.ShowRecords(this);
            //}
            else if (ScName == "Category")
            {
                FrmCLS.FrmMacCategorySp.ShowRecords(this);
            }

            else if (ScName == "Machine")
            {
                FrmCLS.FrmMachineSp.ShowRecords(this);
            }

            else if (ScName == "JobInitiation")
            {
                FrmCLS.FrmJobInitiationNoteSP.ShowRecords(this);
            }

            else if (ScName == "GeneralMatReq")
            {
                FrmCLS.FrmGenMatReqSp.ShowRecords(this);
            }

            else if (ScName == "ProdSchSumm")
            {
                FrmCLS.FrmProdSchSumSp.ShowRecords(this);
            }

            #endregion

            #region Production (Reports)
            else if (ScName == "BOMTreeReport")
            {
                FrmCLS.frmBOMTreeReportSp.ShowRecords(this);
            }

            else if (ScName == "ProdSummRpt")
            {
                FrmCLS.FrmPructSummRptSp.ShowRecords(this);
            }

            else if (ScName == "MatRetInsSum")
            {
                FrmCLS.FrmMatRetInsSumSp.ShowRecords(this);
            }
            #endregion

            #region Quality

            //Master//


            else if (ScName == "ReasonMas")
            {
                FrmCLS.frmReasonsp.ShowRecords(this);
            }
            else if (ScName == "InspSummRpt")
            {
                FrmCLS.FrmRecInspRptsp.ShowRecords(this);
            }

            else if (ScName == "InstrumentMas")
            {
                FrmCLS.FrmInstrumentsp.ShowRecords(this);
            }
            else if (ScName == "GaugeMas")
            {
                FrmCLS.FrmGaugesp.ShowRecords(this);
            }
            else if (ScName == "JigFix")
            {
                FrmCLS.FrmFixturesp.ShowRecords(this);
            }
            //Transaction//

            else if (ScName == "CalibrationEntry")
            {
                FrmCLS.FrmCaliEntrySp.ShowRecords(this);
            }
            else if (ScName == "CUSTINSP")
            {
                FrmCLS.FrmCustInspsp.ShowRecords(this);
            }
            else if (ScName == "SUPPINSP")
            {
                FrmCLS.FrmRecInspsp.ShowRecords(this);
            }
            else if (ScName == "MatReturnInspection")
            {
                FrmCLS.FrmMatReturnInspectionShow.ShowRecords(this);
            }


            else if (ScName == "FinalInsp")
            {
                FrmCLS.FrmFinalInspsp.ShowRecords(this);
            }
            else if (ScName == "PreDeliveryInsp")
            {
                FrmCLS.FrmPreDeliveryInspsp.ShowRecords(this);
            }
            else if (ScName == "InternalFinalInsp")
            {
                FrmCLS.FrmInternalFinalInspectionsp.ShowRecords(this);
            }
            else if (ScName == "SCInsp")
            {
                FrmCLS.FrmSCInspsp.ShowRecords(this);
            }



            else if (ScName == "InpInsp")
            {
                FrmCLS.FrmInpInspsp.ShowRecords(this);
            }

            else if (ScName == "ItemSpecification")
            {
                FrmCLS.FrmItemSpecsp.ShowRecords(this);
            }

                //Report//

            else if (ScName == "InsPending")
            {
                FrmCLS.FrmInsPendingSp.ShowRecords(this);
            }

            else if (ScName == "ScInspRpt")
            {
                FrmCLS.frmsubinsprptsp.ShowRecords(this);
            }

            else if (ScName == "QualityRating")
            {
                FrmCLS.FrmQualityratingforVendorSp.ShowRecords(this);
            }

            else if (ScName == "MatRetSum")
            {
                FrmCLS.FrmMatRetSumSp.ShowRecords(this);
            }

            #endregion

            #region R&D

            else if (ScName == "RndSupEnquiry")
            {
                FrmCLS.FrmRandDSupEnqSp.ShowRecords(this);
            }

            else if (ScName == "RnDSuppQuot")
            {
                FrmCLS.FrmRandDSupQuotSp.ShowRecords(this);
            }

            else if (ScName == "RnDPOSupplier")
            {
                FrmCLS.FrmRandDPOSupplierSp.ShowRecords(this);
            }

            else if (ScName == "RnDSuppPOAmd")
            {
                FrmCLS.FrmRandDSuppPOAmdSp.ShowRecords(this);
            }

            else if (ScName == "RnDSupSch")
            {
                FrmCLS.FrmRnDSupSchSp.ShowRecords(this);
            }

            else if (ScName == "RnDGRN")
            {
                FrmCLS.FrmRnDSupGrnSp.ShowRecords(this);
            }

            else if (ScName == "RnDSUPPINSP")
            {
                FrmCLS.FrmRnDRecInspSp.ShowRecords(this);
            }

            else if (ScName == "RnDJobOrder")
            {
                FrmCLS.FrmRnDJobOrderSp.ShowRecords(this);
            }

            else if (ScName == "RnDJobCard")
            {
                FrmCLS.FrmRnDJobCardSp.ShowRecords(this);
            }

            else if (ScName == "RnDJobInitiation")
            {
                FrmCLS.FrmRnDJobInitiationNoteSp.ShowRecords(this);
            }

            #endregion

            #region Excise

            else if (ScName == "RG23A")
            {
                FrmCLS.FrmRG23APartIIsp.ShowRecords(this);
            }

            else if (ScName == "VatArrival")
            {
                FrmCLS.FrmVatArrivalsp.ShowRecords(this);
            }
            else if (ScName == "ER1")
            {
                FrmCLS.FrmER1Sp.ShowRecords(this);
            }
            else if (ScName == "RG23AI")
            {
                FrmCLS.FrmRG23AISp.ShowRecords(this);
            }

            //else if (ScName == "Annexure1")
            //{
            //    FrmCLS.FrmAnnexureISp.ShowRecords(this);
            //}


            else if (ScName == "RG23CII")
            {
                FrmCLS.FrmRG23CIISp.ShowRecords(this);
            }
            else if (ScName == "RG23C")
            {
                FrmCLS.FrmRG23CSp.ShowRecords(this);
            }

            else if (ScName == "PLA")
            {
                FrmCLS.FrmPLASp.ShowRecords(this);
            }

            #endregion

            else if (ScName == "Grade")
            {
                FrmCLS.FrmGradesp.ShowRecords(this);
            }
            else if (ScName == "Standard")
            {
                FrmCLS.FrmStandardSp.ShowRecords(this);
            }
            #region Costing
            else if (ScName == "MaterialCategory")
            {
                FrmCLS.FrmMaterialCategorySp.ShowRecords(this);
            }
            else if (ScName == "BOM New")
            {
                FrmCLS.FrmBomNewSp.ShowRecords(this);
            }
            else if (ScName == "CompPrice")
            {
                FrmCLS.CompetitorPriceDetailsSp.ShowRecords(this);
            }
            else if (ScName == "GenStdRevNo")
            {
                FrmCLS.FrmGeneralStandardSp.ShowRecords(this);
            }
            else if (ScName == "frmMatMast")
            {
                FrmCLS.frmMatMastSp.ShowRecords(this);
            }
            else if (ScName == "frmRawMatStd")
            {
                FrmCLS.frmRawMatStdsSp.ShowRecords(this);
            }
            else if (ScName == "ProductPrice")
            {
                FrmCLS.ProductPriceSp.ShowRecords(this);
            }
            #endregion
            else if (ScName == "ProductionGrn")
            {
                FrmCLS.FrmProductionGrnsp.ShowRecords(this);
            }
            else if (ScName == "BomCost")
            {
                FrmCLS.FrmBomCostSp.ShowRecords(this);
            }


            }
 # endregion


        private void TxtSearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((int)e.KeyCode == (int)Keys.Down)
                {
                    if (GrdSearch.Rows.Count > 0)
                    {
                        GrdSearch.Focus();
                        GrdSearch.Rows[0].Selected = true;
                    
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
                    if (GrdSearch.Rows.Count > 0)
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
                if (GrdSearch.Rows.Count > 0 && e.RowIndex >= 0)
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
                SW.SWRowHeaderNo(GrdSearch);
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
                if (GrdSearch.SelectedRows.Count > 0)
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
                SW.SWRowHeaderNo(GrdSearch);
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
                //if ((int)e.KeyChar == 13)
                //{
                //    SetDispVar();
                //    ShowRecord(this, FlagName);
                //    this.Close();
                //}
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
                SW.SWRowHeaderNo(GrdSearch);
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
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
        }
    }
}


