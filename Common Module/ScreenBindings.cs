// Screen bindings taken from the existing WinForms designer Click subscriptions.
// Keep these references strongly typed so renamed handlers fail at build time.
using System;

namespace SWOT_MFG
{
    public partial class FrmAccountsMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Accounts");
            navigation.Add(RbtnAccountCategory, RbtnAccountCategory_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnGroupHeader, RbtnGroupHeader_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnSubGroup, RbtnSubGroup_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnAccountMaster, RbtnAccountMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnChangeSubGroup, RbtnChangeSubGroup_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnCostCenterCategory, RbtnCostCenterCategory_Click, rbnbtnCostCentre, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnCostCenter, RbtnCostCenter_Click, rbnbtnCostCentre, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnSubCategory, RbtnSubCategory_Click, rbnbtnCostCentre, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnBankMaster, RbtnBankMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnCashBank, RbtnCashBank_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnChequeBook, RbtnChequeBook_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnDepreciationMapping, RbtnDepreciationMapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnState, RbtnState_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTdsCategory, RbtnTdsCategory_Click, rbnbtnTds, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTDSMast, RbtnTDS_Click, rbnbtnTds, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnLocation, RbtnLocation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTaxGroup, RbtnTaxGroup_Click, rbnbtntax, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTaxMaster, RbtnTaxMaster_Click, rbnbtntax, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(rbnbtnIncomeTax, RbtnIncomeTax_Click, rbnbtntax, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnServiceTaxAbatement, RbtnServiceTaxAbatement_Click, rbnbtntax, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RBNBtnBRSOpen, RBNBtnBRSOpen_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbnLegderMapping, RbnLegderMapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnPayJvMapping, RbtnPayJvMapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RmbtnBankPayment, RmbtnBankPayment_Click, RbtnPayment, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnCashPayment, RmbtnCashPayment_Click, RbtnPayment, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnBankReceipt, RmbtnBankReceipt_Click, RbtnReceipt, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnCashReceipt, RmbtnCashReceipt_Click, RbtnReceipt, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnPurchaseBill, RbtnPurchaseBill_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnAssetJournal, RmbtnAssetJournal_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnExpenseJournal, RmbtnExpenseJournal_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnBtnImportBill, RbnBtnImportBill_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnGeneralJournal, RmbtnGeneralJournal_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnPBillGSt, RbtnPBillGSt_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnExpJournalGST, RbtnExpJournalGST_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnImportBillGST, RbtnImportBillGST_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnPBillApproval, RbtnPBillApproval_Click, RbtnJournal, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnCreditNote, RbtnCreditNote_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnDebitNote, RbtnDebitNote_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnContra, RbtnContra_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnReconciliation, RbtnReconciliation_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnBtnMISBRS, RbnBtnMISBRS_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnPayrollFromJV, RbtnPayrollFromJV_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnPayrollPlanning, RbtnPayrollPlanning_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RBNbtnClosingStk, RBNbtnClosingStk_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnBtnAccountYrtrans, RbnBtnAccountYrtrans_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RBtnChequeRelease, RBtnChequeRelease_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnOpenTBReport, RmbtnOpenTBReport_Click, RbtnTBReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnAbstractTBReport, RmbtnAbstractTBReport_Click, RbtnTBReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnDetailedTBReport, RmbtnDetailedTBReport_Click, RbtnTBReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnLedgerAbstractReport, RmbtnLedgerAbstractReport_Click, RbtnLedgerReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnLedgerDetail, RmbtnLedgerDetail_Click, RbtnLedgerReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnBankPaymentReport, RmbtnBankPaymentReport_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnCashPaymentReport, RmbtnCashPaymentReport_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnBankvocher, RmbtnBankvocher_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(Rmbtncashvocher, Rmbtncashvocher_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnDebitNote, RmbtnDebitNote_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnCreditNoteRep, RbtnCreditNoteRep_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtndebitNoteInvoice, RbtndebitNoteInvoice_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnExpenseJournalReport, RmbtnExpenseJournalReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnGeneralJournalReport, RmbtnGeneralJournalReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnAssetJournalReport, RmbtnAssetJournalReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(rbtnPurBillReport, rbtnPurBillReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnImportPurBillRep, RbtnImportPurBillRep_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RBtnContraRep, RBtnContraRep_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnPurchaseBillVoucher, RbtnPurchaseBillVoucher_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnAdjusterDetails, RbtnAdjusterDetails_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnPayroljv, RbtnPayroljv_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnSalesRegister, RbnBtnSalesRegister_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnPurchaseRegister, RbnBtnPurchaseRegister_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnCenvatRegister, RbnBtnCenvatRegister_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnSeriveInputNew, RbnBtnSeriveInputNew_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnProfitandLoss, RbnBtnProfitandLoss_Click, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(SpBtnOutReceivable, SpBtnOutReceivable_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(SpBtnOutPayable, SpBtnOutPayable_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(SbtnOtherAcc, SbtnOtherAcc_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spasset, spasset_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spcostcenter, spcostcenter_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spdebitpending, spdebitpending_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spbrs, spbrs_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(sptds, sptds_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spdaybook, spdaybook_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spServiceCredit, spServiceCredit_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spserpayable, spserpayable_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spCashFlow, spCashFlow_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RBNUNASSIGNED, RBNUNASSIGNED_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnPbillPending, RbtnPbillPending_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnTallyPur, RbtnTallyPur_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGSTOnlineReturns, RbtnGSTOnlineReturns_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGroupSummary, RbtnGroupSummary_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnGrnSummaryReport, RbnGrnSummaryReport_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnInvSalesGStReturns, RbtnInvSalesGStReturns_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnInvPurchaseGstReturns, RbtnInvPurchaseGstReturns_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGSTR3B, RbtnGSTR3B_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGSTR, RbtnGSTR_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
        }
    }

    public partial class FrmAdminMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Admin");
            navigation.Add(RbtnGrade, RbtnGrade_Click, RbtnSEmpDetails, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnDivision, RbtnDivision_Click, RbtnSEmpDetails, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(ribbonRbtnDepartmentButton1, ribbonRbtnDepartmentButton1_Click, RbtnSEmpDetails, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnDesignation, RbtnDesignation_Click, RbtnSEmpDetails, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnEmployeeType, RbtnEmployeeType_Click, RbtnSEmpDetails, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnEmployeeCategoey, RbtnEmployeeCategoey_Click, RbtnSEmpDetails, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnEmployee, RbtnEmployee_Click, RbtnSEmpDetails, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RBtnUserCreation, RBtnUserCreation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RBTNModuleDetails, RBTNModuleDetails_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnEncryption, ribbonButton1_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbnbtnSettingScreen, RbnbtnSettingScreen_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(Rbn_ClientMaster, Rbn_ClientMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnRoleMaster, RbtnRoleMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(rbtnresetpassword, resetpassword_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnMailProcess, RbtnMailProcess_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnApprovalSetup, RbtnApprovalSetup_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnAppValueWise, RbtnAppValueWise_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnRollMasterReport, RbtnRollMasterReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(Rbtn_TableDetails, Rbtn_TableDetails_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(IAFTDocuments, IAFTDocuments_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
        }
    }

    public partial class FrmBudget
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Budget");
            navigation.Add(rbnbtnBudgetMain, rbnbtnBudgetMain_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnBudgetGroup, rbnbtnBudgetGroup_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnBudSubGroup, rbnbtnBudSubGroup_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnRecordDet, rbnbtnRecordDet_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnBudgetProposal, rbnbtnBudgetProposal_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
            navigation.Add(RbtnCSVsExpenses, RbtnCSVsExpenses_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
            navigation.Add(ribbonButton1, ribbonButton1_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
            navigation.Add(RbtnLedgerMapping, RbtnLedgerMapping_Click, RgrpOrderProcessMaster, ribbonTab2, RbnRandD);
        }
    }

    public partial class FrmCostingMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Costing");
            navigation.Add(RbtnCustomer, RbtnCustomer_Click, RbtnParty, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnVendor, RbtnVendor_Click, RbtnParty, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnCustGroup, RbtnCustGroup_Click, RbtnParty, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnProdFamily, RbtnProdFamily_Click, RbtnProduct, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnProductPrice, RbtnProductPrice_Click, RbtnProduct, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnCompetitorPrice, RbtnCompetitorPrice_Click, RbtnProduct, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnUom, RbtnUom_Click, RbtnMaterial, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnMaterialCat, RbtnMaterialCat_Click, RbtnMaterial, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnMatSpec, RbtnMatSpec_Click, RbtnMaterial, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnMaterialmas, RbtnMaterialmas_Click, RbtnMaterial, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnBOM, RbtnBOM_Click, RbtnMaterial, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnGenStd, RbtnGenStd_Click, RbtnCostStandard, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnRawMatStd, RbtnRawMatStd_Click, RbtnCostStandard, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnBillprocess, RbtnBillprocess_Click, RbtnCostStandard, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnOperation, RbtnOperation_Click, RbtnProcesses, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnWorkCenterCategory, RbtnWorkCenterCategory_Click, RbtnProcesses, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnWorkCenter, RbtnWorkCenter_Click, RbtnProcesses, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnToolsetup, RbtnToolsetup_Click, RbtnProcesses, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnScProcess, RbtnScProcess_Click, RbtnProcesses, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnProcessCostStd, RbtnProcessCostStd_Click, RbtnProcesses, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(btnPackingCost, btnPackingCost_Click, RbtnProcesses, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnQuotpre, RbtnQuotpre_Click, RbtnQuotPrep, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnRmOpen, RbtnRmOpen_Click, RbtnMatGapAnal, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnOtherMaterialOpen, RbtnOtherMaterialOpen_Click, RbtnMatGapAnal, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnDepartment, RbtnDepartment_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnCustSupplies, RbtnCustSupplies_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnMainGroupCosting, RbtnMainGroupCosting_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnSubGroupCosting, RbtnSubGroupCosting_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnPartyExpenseUpload, RbtnPartyExpenseUpload_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnAssingnCosthead, RbtnAssingnCosthead_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnCashEntry, RbtnCashEntry_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnAccExpManual, RbtnAccExpManual_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnOtherIncomeUpload, RbtnOtherIncomeUpload_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnCustRetUpload, RbtnCustRetUpload_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnPLA, RbtnPLA_Click, RbtnAccounts, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnProductCose, RbtnProductCose_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnCostLevel1, RbtnCostLevel1_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnCostLevel2, RbtnCostLevel2_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnMaterialConsRpt, RbtnMaterialConsRpt_Click, RibbontabReports, RbtbReports, RbnPurchase);
        }
    }

    public partial class FrmDashboardMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Dashboard");
            navigation.Add(RbtnSalseDash, RbtnSalseDash_Click, RbtnSalesDashBoard, ribbonTab1, RbnStores);
            navigation.Add(RbtnEnquiryDahboard, RbtnEnquiryDahboard_Click, RbtnSalesDashBoard, ribbonTab1, RbnStores);
            navigation.Add(Rbtnpurchasepending, Rbtnpurchasepending_Click, RbtnSalesDashBoard, ribbonTab1, RbnStores);
            navigation.Add(ribbonButton1, ribbonButton1_Click_1, RbtnSalesDashBoard, ribbonTab1, RbnStores);
            navigation.Add(Rbtnproddashboard, Rbtnproddashboard_Click, ribbonSplitButton4, RbtnSalesDashBoard, ribbonTab1, RbnStores);
            navigation.Add(RbtnOperatorWiseOp, RbtnOperatorWiseOp_Click, ribbonSplitButton4, RbtnSalesDashBoard, ribbonTab1, RbnStores);
            navigation.Add(RbtnMachineWiseProduction, RbtnMachineWiseProduction_Click, ribbonSplitButton4, RbtnSalesDashBoard, ribbonTab1, RbnStores);
            navigation.Add(RbtnJobpriority, RbtnJobpriority_Click, ribbonSplitButton4, RbtnSalesDashBoard, ribbonTab1, RbnStores);
        }
    }

    public partial class FrmExcise
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "GST taxation");
            navigation.Add(rbnbtnAnnexureI, rbnbtnAnnexureI_Click, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(rbnbtnAnnexureII, rbnbtnAnnexureII_Click, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnCstPurchase, RbnBtnCstPurchase_Click_1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnRG1, RbnBtnRG1_Click_1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RBNBtnER1, RBNBtnER1_Click, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(rg1screenreport, rg1screenreport_Click, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnInvSalesGStReturns, RbtnInvSalesGStReturns_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnInvPurchaseGstReturns, RbtnInvPurchaseGstReturns_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGSTR3B, RbtnGSTR3B_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGSTR, RbtnGSTR_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnSCIn, RbtnSCIn_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(Rbtnoutward, Rbtnoutward_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnITc, RbtnITc_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnVatArrival, RbnBtnVatArrival_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnBtnAnnexure, RbnBtnAnnexure_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnBtnAnnexure2, RbnBtnAnnexure2_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnAnnuxure3, RbtnAnnuxure3_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(rbnbtnRG23C, rbnbtnRG23C_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(rbnbtnRg23AI, rbnbtnRg23AI_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnBtnRG23AII, RbnBtnRG23AII_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RBNBTNRG23CII, RBNBTNRG23CII_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnbtnPLA, RbnbtnPLA_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
        }
    }

    public partial class FrmHRMSPayrollMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Payroll");
            navigation.Add(RbtnCompany, RbtnCompany_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnInterviewFactor, RbtnInterviewFactor_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnTerms, RbtnTerms_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnApprasialFactor, RbtnApprasialFactor_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnAssFact, RbtnAssFact_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnAssConFact, RbtnAssConFact_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnAssesCon, RbtnAssesCon_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnQuestionaries, RbtnQuestionaries_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnCallLetter, RbtnCallLetter_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnInterviewprocss, RbtnInterviewprocss_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnOfferletter, RbtnOfferletter_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnJoinLetter, RbtnJoinLetter_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnConfirmation, RbtnConfirmation_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnInduction, RbtnInduction_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnPerformance, RbtnPerformance_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnServiceCertifcate, RbtnServiceCertifcate_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbnCall, RbnCall_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(Rbtnoffer, Rbtnoffer_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnConfirmationrpt, RbtnConfirmationrpt_Click, REPORTS, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnJoiningLetter, RbtnJoiningLetter_Click, REPORTS, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnServiceCertificate, RbtnServiceCertificate_Click, REPORTS, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(Rbtnprogram, Rbtnprogram_Click, REPORTS, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnInterview, RbtnInterview_Click, REPORTS, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(ribbonButton1, ribbonButton1_Click, REPORTS, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
        }
    }

    public partial class FrmMDIMaintenance
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Maintenance");
            navigation.Add(RbtnMaintenanceItem, RbtnMaintenanceItem_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbnBtnMainType, RbnBtnMainType_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbnBtnCheckList, RbnBtnCheckList_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbnBtnMacChk, RbnBtnMacChk_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbnBtnMacSpares, RbnBtnMacSpares_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbnBtnMainReason, RbnBtnMainReason_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbtnMtbrTarget, RbtnMtbrTarget_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbtnMeterReadingC, RbtnMeterReadingC_Click, RgrpPurchaseMaster, ribbonTab1, RbnMaintenance);
            navigation.Add(RbtnMaintenanceSchedule, RbtnMaintenanceSchedule_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnEmployeeAssingn, RbtnEmployeeAssingn_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnAssignmentConf, RbtnAssignmentConf_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbnBtnBDReq, RbnBtnBDReq_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbnBtnBDMain, RbnBtnBDMain_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnMacBrkDownMainAcknowledge, RbtnMacBrkDownMainAcknowledge_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnMainSch1, RbtnMainSch1_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnMainPlanConfir, RbtnMainPlanConfir_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnMetarReading, RbtnMetarReading_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnAvailableMtbf, RbtnAvailableMtbf_Click, RbtnMainOther, RgrpOrderProcessTransaction, ribbonTab2, RbnMaintenance);
            navigation.Add(RbtnMachineCard, RbtnMachineCard_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnGraphicalRpt, RbtnGraphicalRpt_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnMaintenanceRbt, RbtnMaintenanceRbt_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnMaintenanceHistory, RbtnMaintenanceHistory_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnMaintenanceItemList, RbtnMaintenanceItemList_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnChkList, RbtnChkList_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnSpareRpt, RbtnSpareRpt_Click, ribbonSplitButton1, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnPreventRpt, RbtnPreventRpt_Click, ribbonSplitButton1, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnMaintainanceAvailability, RbtnMaintainanceAvailability_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnOEEREPORT, RbtnOEEREPORT_Click, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnMeterRedingReport, RbtnMeterRedingReport_Click, ribbonSplitButton2, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnBreakDownSummary, RbtnBreakDownSummary_Click, ribbonSplitButton2, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnMTBFDetails, RbtnMTBFDetails_Click, ribbonSplitButton2, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnUpTimeDEtails, RbtnUpTimeDEtails_Click, ribbonSplitButton2, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnBreakDwn, RbtnBreakDwn_Click, RbtnScreenRpt, RgrpStoresReport, ribbonTab3, RbnMaintenance);
            navigation.Add(RbtnRptMaintance, RbtnRptMaintance_Click, RbtnScreenRpt, RgrpStoresReport, ribbonTab3, RbnMaintenance);
        }
    }

    public partial class FrmNONAccountsMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Accounts");
            navigation.Add(RbtnAccountCategory, RbtnAccCategory_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnGroupHeader, RbtnGroupHeader_Click_1, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnAccountMaster, RbtnAccountMaster_Click_1, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnBankMaster, RbtnBankMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnChequeBook, RbtnChequeBook_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnDepreciationMapping, RbtnDepreciationMapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnState, RbtnState_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTdsCategory, RbtnTdsCategory_Click, rbnbtnTds, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTDSMast, RbtnTDS_Click, rbnbtnTds, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnLocation, RbtnLocation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTaxGroup, RbtnTaxGroup_Click, rbnbtntax, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnTaxMaster, RbtnTaxMaster_Click, rbnbtntax, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnServiceTaxAbatement, RbtnServiceTaxAbatement_Click, rbnbtntax, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbtnBillType, RbtnBillType_Click, RgrpOrderProcessMaster, ribbonTab1, RbnAccounts);
            navigation.Add(RbnNonAccPurchaseBill, RbnNonAccPurchaseBill_Click, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbnNonAccPurchaseBillApproval, RbnNonAccPurchaseBillApproval_Click, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnPayment, RbtnPayment_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnReceipt, RbtnReceipt_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnCreditNote, RbtnCreditNote_Click_1, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RbtnDebitNote, RbtnDebitNote_Click_1, RgrpOrderProcessTransaction, ribbonTab2, RbnAccounts);
            navigation.Add(RmbtnOpenTBReport, RmbtnOpenTBReport_Click, RbtnTBReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnAbstractTBReport, RmbtnAbstractTBReport_Click, RbtnTBReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnDetailedTBReport, RmbtnDetailedTBReport_Click, RbtnTBReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnLedgerAbstractReport, RmbtnLedgerAbstractReport_Click, RbtnLedgerReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnLedgerDetail, RmbtnLedgerDetail_Click, RbtnLedgerReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnBankPaymentReport, RmbtnBankPaymentReport_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnCashPaymentReport, RmbtnCashPaymentReport_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnBankvocher, RmbtnBankvocher_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(Rmbtncashvocher, Rmbtncashvocher_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnDebitNote, RmbtnDebitNote_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnCreditNoteRep, RbtnCreditNoteRep_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnDebitInvoiceNote, RbtnDebitInvoiceNote_Click, RbtnPaymentReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnExpenseJournalReport, RmbtnExpenseJournalReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnGeneralJournalReport, RmbtnGeneralJournalReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RmbtnAssetJournalReport, RmbtnAssetJournalReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(rbtnPurBillReport, rbtnPurBillReport_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnImportPurBillRep, RbtnImportPurBillRep_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RBtnContraRep, RBtnContraRep_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnPurchaseBillVoucher, RbtnPurchaseBillVoucher_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnAdjusterDetails, RbtnAdjusterDetails_Click, RbtnJournalReport, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnSalesRegister, RbnBtnSalesRegister_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnPurchaseRegister, RbnBtnPurchaseRegister_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnCenvatRegister, RbnBtnCenvatRegister_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnSeriveInputNew, RbnBtnSeriveInputNew_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnPurchaseRegisterGST, RbtnPurchaseRegisterGST_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnAuditPurchaseFrmt, RbtnAuditPurchaseFrmt_Click, rbnbtnRegister, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbnBtnProfitandLoss, RbnBtnProfitandLoss_Click, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(SpBtnOutReceivable, SpBtnOutReceivable_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(SpBtnOutPayable, SpBtnOutPayable_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(SbtnOtherAcc, SbtnOtherAcc_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnOutSatndingRemaineder, RbtnOutSatndingRemaineder_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnOutstandingAgeing, RbtnOutstandingAgeing_Click, RbtnSpOutstanding, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spasset, spasset_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spcostcenter, spcostcenter_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spdebitpending, spdebitpending_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spbrs, spbrs_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(sptds, sptds_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spdaybook, spdaybook_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spServiceCredit, spServiceCredit_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spserpayable, spserpayable_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(spCashFlow, spCashFlow_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RBNUNASSIGNED, RBNUNASSIGNED_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnPbillPending, RbtnPbillPending_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnTallyPur, RbtnTallyPur_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGSTOnlineReturns, RbtnGSTOnlineReturns_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGroupSummary, RbtnGroupSummary_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtncustReceipt, RbtncustReceipt_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(Rbtnpayamentrpt, Rbtnpayamentrpt_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnReceiptSumaryReport, RbtnReceiptSumaryReport_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnSupGrnSummary, RbtnSupGrnSummary_Click, Sprbngeneral, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnInvSalesGStReturns, RbtnInvSalesGStReturns_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnInvPurchaseGstReturns, RbtnInvPurchaseGstReturns_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnGSTR3B, RbtnGSTR3B_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnSCIn, RbtnSCIn_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(Rbtnoutward, Rbtnoutward_Click, RSplGSTREturns, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnSalesRegister, RbtnSalesRegister_Click, RsplTallyFormat, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnTallyPaymentdetails, RbtnTallyPaymentdetails_Click, RsplTallyFormat, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnTallyPurchaseRegister, RbtnTallyPurchaseRegister_Click, RsplTallyFormat, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
            navigation.Add(RbtnReceiptrpt, RbtnReceiptrpt_Click, RsplTallyFormat, RgrpOrderProcessReport, ribbonTab3, RbnAccounts);
        }
    }

    public partial class FrmNPD
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "NPD");
            navigation.Add(RbtnPartMaster, RbtnPartMaster_Click_1, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnCFT, RbtnCFT_Click, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnFeasibilityReview, RbtnFeasibilityReview_Click, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnAPQP, RbtnAPQP_Click, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnRiskAnalysis, RbtnRiskAnalysis_Click_1, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnOrdReviewCheck, RbtnOrdReviewCheck_Click, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnProcessInput, RbtnProcessInput_Click, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnNET, RbtnNET_Click_1, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnTeam, RbtnTeam_Click, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnSpecialCharacteristics, RbtnSpecialCharacteristics_Click, RbnNPDTransaction, ribbonTab2, RbnNPD);
            navigation.Add(RbtnSpecialProduct, RbtnSpecialProduct_Click, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnPS, RbtnPS_Click_1, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnCharacteristicMatrix, RbtnCharacteristicMatrix_Click_1, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnPFMEA, RbtnPFMEA_Click_1, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnPLCP, RbtnPLCP_Click_1, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnSPCL, RbtnSPCL_Click, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnMeasurementSystemAnalysisplan, RbtnMeasurementSystemAnalysisplan_Click, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnProcessValidation, RbtnProcessValidation_Click, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnOperationStandard, RbtnOperationStandard_Click, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnFMEAREP, RbtnFMEAREP_Click, RibbontabReports, RbtnProductDesign, RbnNPD);
            navigation.Add(RbtnPE, RbtnPE_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnAPQPMeasurable, RbtnAPQPMeasurable_Click_1, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnThingsGoneRight, RbtnThingsGoneRight_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnQualityPlanningTimeOff, RbtnQualityPlanningTimeOff_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnPLCPApproval, RbtnPLCPApproval_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnQPSApproval, RbtnQPSApproval_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnPartSubWarrant, RbtnPartSubWarrant_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnPPAP, RbtnPPAP_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnPPAPCheckList, RbtnPPAPCheckList_Click, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnRFQM1, RbtnRFQM1_Click, RbtnRFQMain, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnRFQApproval, RbtnRFQApproval_Click, RbtnRFQMain, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnRFQReport, RbtnRFQReport_Click, RbtnRFQMain, ribbonGroup1, RbtnProcessDesign, RbnNPD);
            navigation.Add(RbtnMSAScreen, RbtnMSAScreen_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnBOM, RbtnBOM_Click_1, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnMouldingSpec, RbtnMouldingSpec_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnDocumentation, RbtnDocumentation_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnProductQuality, RbtnProductQuality_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnTimingPlan, RbtnTimingPlan_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnQualityControl, RbtnQualityControl_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnIndustrialRubberProducts, RbtnIndustrialRubberProducts_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnLaboratoryQualityManual, RbtnLaboratoryQualityManual_Click, ribbonGroup2, RbtnProduct, RbnNPD);
            navigation.Add(RbtnCustomize1, RbtnCustomize1_Click, ribbonGroup3, RBtnFeebBack, RbnNPD);
            navigation.Add(RbtnCustomize2, RbtnCustomize2_Click, ribbonGroup3, RBtnFeebBack, RbnNPD);
        }
    }

    public partial class FrmOrderProcessMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Marketing");
            navigation.Add(tbtnArea, tbtnArea_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnState, RbtnState_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnLocation, RbtnLocation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnCustomer, RbtnCustomer_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnUOM, RbtnUOM_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnFieldForce, RbtnFieldForce_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnMFGLocation, RbtnMFGLocation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnCurrency, RbtnCurrency_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnDiscount, RbtnDiscount_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RBNBtnCustomerBankDet, RBNBtnCustomerBankDet_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnTariffMaster, RbtnTariffMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnBlockMaster, RbtnBlockMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(spChainStore, spChainStore_Click, Rbtngeneral, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(spSalesHierarchy, spSalesHierarchy_Click, Rbtngeneral, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(spSalesStructure, spSalesStructure_Click, Rbtngeneral, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(spIncentiveDetails, spIncentiveDetails_Click, Rbtngeneral, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(SplDisStructure, SplDisStructure_Click, Rbtngeneral, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbnBtnCustItemMap, RbnBtnCustItemMap_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbnCustomerGroupMaster, RbnCustomerGroupMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnBusinessVertical, RbtnBusinessVertical_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnFeasibilityStudy, RbtnFeasibilityStudy_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnCostEst, RbtnCostEst_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnConRev, rbtnConRev_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnCostCategory, RbtnCostCategory_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnFamilyMapping, RbtnFamilyMapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnFinishedcategory, RbtnFinishedcategory_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnFeasibility, RbtnFeasibility_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnCertificationList, RbtnCertificationList_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnItemSpec, RbtnItemSpec_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnCatMast, RbtnCatMast_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnCustNotSaleItemMap, RbtnCustNotSaleItemMap_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnDocumentMaster, RbtnDocumentMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnCustomerVsDocument, RbtnCustomerVsDocument_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnCustEnquiry, RbtnCustEnquiry_Click_1, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnCustomerEnquiryAss, RbtnCustomerEnquiryAss_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnPartMaster, RbtnPartMaster_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnFeasibilityReview, RbtnFeasibilityReview_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(ribbonButton1, ribbonButton1_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RBtnCustQuot, RBtnCustQuot_Click_2, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnQuotationApp, RbtnQuotationApp_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnApprovalReverseProcess, RbtnApprovalReverseProcess_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnEnquiryBOM, RbtnEnquiryBOM_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnEnqFlowprocess, RbtnEnqFlowprocess_Click, RbtnCust, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnWorkOrderGST, rbtnWorkOrderGST_Click, RBtnCustWorkOrder, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnWorkOrderAmdGST, rbtnWorkOrderAmdGST_Click, RBtnCustWorkOrder, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnApproval, rbtnApproval_Click, RBtnCustWorkOrder, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnContactReview, RbtnContactReview_Click, RBtnCustWorkOrder, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(Rbtn_OrderAcceptance, Rbtn_OrderAcceptance_Click, RBtnCustWorkOrder, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnCustSch, rbtnCustSch_Click, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnCustSchAmd, rbtnCustSchAmd_Click, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnSchApproval, rbtnSchApproval_Click, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnTenSchedule, rbtnTenSchedule_Click, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnDespatchPlan, rbtnDespatchPlan_Click_1, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnInvoicePendingDetails, RbtnInvoicePendingDetails_Click, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnDespatchPlanUpload, RbtnDespatchPlanUpload_Click, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnDespatchplanRelease, RbtnDespatchplanRelease_Click, RbtnSchedule, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnDC, rbtnDC_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(rbtnInvoiceGST, rbtnInvoiceGST_Click_1, RbtnInvoices, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbnSalesreturn, RbnSalesreturn_Click_1, RbtnInvoices, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnSaleClassi, RbtnSaleClassi_Click_1, RbtnInvoices, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbnPurchasereturn, RbnPurchasereturn_Click, RbtnInvoices, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnInvoiceApproval, RbtnInvoiceApproval_Click, RbtnInvoices, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnJSonInvoice, RbtnJSonInvoice_Click, RbtnInvoices, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RBtnDespatchVsInvoice, RBtnDespatchVsInvoice_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(ribBtnHundiGrn, ribBtnHundiGrn_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnExportInvoice1, RbtnExportInvoice1_Click, RbtnExport, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnARE1, RbtnARE1_Click_1, RbtnExport, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnCT3Entry, RbtnCT3Entry_Click_1, RbtnExport, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnpackingSLip, RbtnpackingSLip_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnDesignReg, RbtnDesignReg_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnDesignApproval, RbtnDesignApproval_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtSalesMaster, RbtSalesMaster_Click_1, RntnmasterReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomerEnquiry, RbtnCustomerEnquiry_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomerQuotation, RbtnCustomerQuotation_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomerWorkOrder, RbtnCustomerWorkOrder_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomerWorkOrderAmnd, RbtnCustomerWorkOrderAmnd_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomerSchedule, RbtnCustomerSchedule_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomerScheduleAmnd, RbtnCustomerScheduleAmnd_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnDCDetails, RbtnDCDetails_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnDespatchPlaRbt, RbtnDespatchPlaRbt_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RBtnFactInvReport, RBtnFactInvReport_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RBtnExpInvReport, RBtnExpInvReport_Click_2, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPackingRpt, RbtnPackingRpt_Click_2, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnAreREport, RbtnAreREport_Click_1, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPacking, RbtnPacking_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnOrderReview, RbtnOrderReview_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnOrderAcceptance, RbtnOrderAcceptance_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbtn_SalesRegister, Rbtn_SalesRegister_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCostEstimation, RbtnCostEstimation_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtWorkOrderRpt, RbtWorkOrderRpt_Click_1, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbnSchduleSummary, RbnSchduleSummary_Click_2, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnDeliveryChallenSummaryReport, RbtnDeliveryChallenSummaryReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtInvoiceRptNew, RbtInvoiceRptNew_Click_1, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPartVsSalesRpt, RbtnPartVsSalesRpt_Click_1, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbBtnHundiGrnrpt, RbBtnHundiGrnrpt_Click_2, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnHSN, RbtnHSN_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnEnquiryNew, RbtnEnquiryNew_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnMachineStatus, RbtnMachineStatus_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbnEnquiryReport, RbnEnquiryReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(rbnquotationReport, rbnquotationReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnTenSchReport, RbtnTenSchReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnEnquiryRpt, RbtnEnquiryRpt_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnQuotation, RbtnQuotation_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPlanReport, RbtnPlanReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPlanFailureReport, RbtnPlanFailureReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnSalesReturnReport, RbtnSalesReturnReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtWOInvPnd, RbtWOInvPnd_Click, RbtnSummary, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtSchDes, RbtSchDes_Click, RbtnSummary, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnEnqQuotPnd, RbtnEnqQuotPnd_Click, RbtnSummary, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnHundiGrnPndRpt, RbtnHundiGrnPndRpt_Click_2, RbtnSummary, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbtn_OutstandingBills, Rbtn_OutstandingBills_Click, RbtnSummary, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnSACDashbrdrpt, RbtnSACDashbrdrpt_Click, RbtnSummary, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnGRNTopPart, RbtnGRNTopPart_Click, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnInvTopCust, RbtnInvTopCust_Click, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnInvTopPart, RbtnInvTopPart_Click, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnSalesSumRpt, RbtnSalesSumRpt_Click, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnInvoiceItemGraph, RbtnInvoiceItemGraph_Click, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RsbnGraphicalReport, RsbnGraphicalReport_Click_1, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtFGTargetVsActual, RbtFGTargetVsActual_Click, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnQuantityMis, RbtnQuantityMis_Click, RbtnMISReports, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomizedReport, RbtnCustomizedReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnSalesDashboard, RbtnSalesDashboard_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnTurnoverCostRpt, RbtnTurnoverCostRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnEnquiryDahboard, RbtnEnquiryDahboard_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnProdPlan, RbtnProdPlan_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(SalesDashBoard, SalesDashBoard_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(rbtnautoewb, rbtnautoewb_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(ribbonButton2, ribbonButton2_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
        }
    }

    public partial class FrmPayrollMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Payroll");
            navigation.Add(RbtnGrade, RbtnGrade_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnDivision, RbtnDivision_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnDepartment, RbtnDepartment_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnDesignation, RbtnDesignation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnEmployeeType, RbtnEmployeeType_Click_1, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnEmployeeCategoey, RbtnEmployeeCategoey_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnEmployee, RbtnEmployee_Click_1, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnContractWorker, RbtnContractWorker_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(rbnbtnEmpLocMap, rbnbtnEmpLocMap_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnSkillMaster, RbtnSkillMaster_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnSkillUpdate, RbtnSkillUpdate_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnSkillMatrixReport, RbtnSkillMatrixReport_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnEmpopMap, RbtnEmpopMap_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnEmployeeMasterUpload, RbtnEmployeeMasterUpload_Click, RbtnEmployeeGroup, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnLeaveCalendar, RbtnLeaveCalendar_Click, RbtnLeave, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnLeaveSettings, RbtnLeaveSettings_Click, RbtnLeave, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnNonWorkingSatureday, RbtnNonWorkingSatureday_Click, RbtnLeave, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnApprovalMaster, RbtnApprovalMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnPayElement, RbtnPayElement_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnPaySlipOrder, RbtnPaySlipOrder_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnElementCalculationFixing, RbtnElementCalculationFixing_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnLeaveOpening, RbtnLeaveOpening_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnPayElementMapping, RbtnPayElementMapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnShiftMaster, RbtnShift_Click, RbtnShift, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbnRotationalShift, RbnRotationalShift_Click, RbtnShift, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbnShiftChangeMaster, RbnShiftChangeMaster_Click, RbtnShift, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnElementCondition, RbtnElementCondition_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnMobileDetails, RbtnMobileDetails_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnRuleEngine, RbtnRuleEngine_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnLeaveEnCashment, RbtnLeaveEnCashment_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbnAtnPunchReport, RbnAtnPunchReport_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(rbtnPowerMaster, rbtnPowerMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnPayroll);
            navigation.Add(RbtnSalaryProcessManual, RbtnSalaryProcessManual_Click, OTWeeklyReport, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnOTWagesReport, RbtnOTWagesReport_Click, OTWeeklyReport, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(ribbonButton1, ribbonButton1_Click_1, OTWeeklyReport, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnWeeklySplitSumry, RbtnWeeklySplitSumry_Click, OTWeeklyReport, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(SpLeaveRequest, SpLeaveRequest_Click, spRequest, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(spLeaveform, spLeaveform_Click, spRequest, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnPermissionAppr, RbtnPermissionAppr_Click, spRequest, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnLeaveRequestApproval, RbtnLeaveRequestApproval_Click, spRequest, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnODRequest, RbtnODRequest_Click, spRequest, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnODApproval, RbtnODApproval_Click, spRequest, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnAttendanceEntry1, RbtnAttendanceEntry1_Click, RSBNAttendanceEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnInOut, RbtnInOut_Click, RSBNAttendanceEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbnOTFORM, RbnOTFORM_Click, RSBNAttendanceEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbnAttendanceChange, RbnAttendanceChange_Click, RSBNAttendanceEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnAttendance, RbtnAttendance_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbnManualAmount, RbnManualAmount_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnSalaryProcess, RbtnSalaryProcess_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnLoanRequest, RbtnLoanRequest_Click, RbtnLoan, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnLoanApproval, RbtnLoanApproval_Click, RbtnLoan, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnLoanSplitup, RbtnLoanSplitup_Click, RbtnLoan, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnLoanCalculation, RbtnLoanCalculation_Click, RbtnLoan, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnLOPCalculation, RbtnLOPCalculation_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnOTEstimation, RbtnOTEstimation_Click, RbtnOverTime, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnOTAllocation, RbtnOTAllocation_Click, RbtnOverTime, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnOTConfirmation, RbtnOTConfirmation_Click, RbtnOverTime, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnOTCalculation, RbtnOTCalculation_Click, RbtnOverTime, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnOtCalNew, RbtnOtCalNew_Click, RbtnOverTime, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnBattaUpdation, RbtnBattaUpdation_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(spmobilededution, spmobilededution_Click, spdedution, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(splwfdedution, splwfdedution_Click, spdedution, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnBonusDetails, RbtnBonusDetails_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnReimbursementDetails, RbtnReimbersementDetails_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnArrearDetails, RbtnArrearDetails_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbnBtnFandF, RbnBtnFandF_Click_1, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(SpResignationForm, SpResignationForm_Click, spresignation, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(SpResignationApp, SpResignationApp_Click, spresignation, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(SpFinalSettlement, SpFinalSettlement_Click, spresignation, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RBnBtnLta, RBnBtnLta_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RptnLWF, RptnLWF_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnWoOrderContactor, RbtnWoOrderContactor_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnFoodDeduction1, RbtnFoodDeduction1_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnSalaryPay, RbtnSalaryPay_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnSalaryProcessTrial, RbtnSalaryProcessTrial_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnPayroll);
            navigation.Add(RbtnPaySlip, RbtnPaySlip_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnESIReport, RbtnESIReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnPFReport, RbtnPFReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnAttendanceDetails, RbtnAttendanceDetails_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(rbnbtnPTRpt, rbnbtnPTRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(rbnbtnPunchRpt, rbnbtnPunchRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnbtnSalaryProcess, RbnbtnSalaryProcess_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnEmpCtc, RbnBtnEmpCtc_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnSalSta, RbnBtnSalSta_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnForm1, RbnBtnForm1_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnForm15, RbnBtnForm15_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(rbnBtnForm25, rbnBtnForm25_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(rbnBtnFormD, rbnBtnFormD_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnWages, RbnBtnWages_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnForm9, RbnBtnForm9_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnForm19, RbnBtnForm19_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnform13, RbnBtnform13_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnFrom10C, RbnBtnFrom10C_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnLoanOutstanding, RbnLoanOutstanding_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnPunchChangeReports, RbnPunchChangeReports_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnArrearprocessrpt, RbnArrearprocessrpt_Click, RbnFormsSplit, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnBtnLWF, ribbonButton1_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(SpEmpJoinDetails, SpEmpJoinDetails_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(spEMpBirthDay, spEMpBirthDay_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(spleavecalender, spleavecalender_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(spbonusdetails, spbonusdetails_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(spemployeedetails, spemployeedetails_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnApprovalStaus, RbtnApprovalStaus_Click, ribbonSplitButton1, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RBtnOTAllocationRpt, RBtnOTAllocationRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnLeaveBalance, RbnLeaveBalance_Click, RbnLeave, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnRotationalShiftReport, RbnRotationalShiftReport_Click, RbnLeave, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnEmployeereport, RbnEmployeereport_Click, RbnLeave, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnPayslip, RbnPayslip_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnESi, RbnESi_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnPF, RbnPF_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnAttendance, RbnAttendance_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbnSalaryStatement, RbnSalaryStatement_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnTDSNEWReport, RbtnTDSNEWReport_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(Rbtnpayele, Rbtnpayele_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnSalaryProcessSummRpt, RbtnSalaryProcessSummRpt_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RBTNsalaryProcessrpt, RBTNsalaryProcessrpt_Click, ribbonSplitButton2, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnPayType, RbtnPayType_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnEmployeeMealCount, RbtnEmployeeMealCount_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
            navigation.Add(RbtnFoodDeductionRpt, RbtnFoodDeductionRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnPayroll);
        }
    }

    public partial class FrmPurchaseCutomizeReportMDI
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Purchase");
            navigation.Add(RbtnAverage, RbtnAverage_Click, POAverageReport, ribbonTab3, RbnAvg);
        }
    }

    public partial class FrmProductionCustomizedReporttMDI
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Production");
            navigation.Add(RbtnToolHistoryRpt, RbtnToolHistoryRpt_Click, RbtnToolHis, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnPRoductCost, RbtnPRoductCost_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(Rbtn_MachineVsSummary, Rbtn_MachineVsSummary_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(Rbtn_OEEReportNew, Rbtn_OEEReportNew_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnRamOEE, RbtnRamOEE_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(Rbtnplanvsactualreport, Rbtnplanvsactualreport_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
        }
    }

    public partial class frmProductionMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Production");
            navigation.Add(tbtnOperation, tbtnOperation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnFlowProcess, RbtnFlowProcess_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnBOM, RbtnBOM_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnBOMApproval, RbtnBOMApproval_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnMachineCategory, RbtnMachineCategory_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnMachineDetails, RbtnMachineDetails_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnMouldDetails, RbtnMouldDetails_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnStickerConfiguration, RbnStickerConfig_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnFlowProcessApp, RbtnFlowProcessApp_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(ToolMaster, ToolMaster_Click, ribbonMenu1, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(ToolFamily, ToolFamily_Click, ribbonMenu1, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnSharingLayout, RbtnSharingLayout_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnShearingLayoutApproval, RbtnShearingLayoutApproval_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnPartVsMachineMapp, RbtnPartVsMachineMapp_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnProdTypeVsFlowProcess, RbtnProdTypeVsFlowProcess_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnShiftMaster, RbtnShiftMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnMachineMapping, RbtnMachineMapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnOperationOredr, RbtnOperationOredr_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(rbtnBatchCreation, rbtnBatchCreation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnUnitVsPartMap, RbtnUnitVsPartMap_Click, RgrpOrderProcessMaster, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnProductionSchedule, RbtnProductionSchedule_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnShearingPlan, RbtnShearingPlan_Click, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnJobCard, RbtnJobCard_Click_1, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnJobInitiation, RbtnJobInitiation_Click_1, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RBtnJobCardTransfer, RBtnJobCardTransfer_Click, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnJobCardColsed, RbtnJobCardColsed_Click, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnPlanVsActual, RbtnPlanVsActual_Click, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(ribbonButton2, ribbonButton2_Click_1, ribbonSplitButton1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnMaterialRequest, RbtnMaterialRequest_Click_1, ribbonSplitButton2, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnGeneralRequest, RbtnGeneralRequest_Click_1, ribbonSplitButton2, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnShearingReq, RbtnShearingReq_Click_1, ribbonSplitButton2, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbnReworkMatReq, RbnReworkMatReq_Click_1, ribbonSplitButton2, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnDisAssembleMaterialRequest, RbtnDisAssembleMaterialRequest_Click, ribbonSplitButton2, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(Rbtn_FinalProductRequsition, Rbtn_FinalProductRequsition_Click, ribbonSplitButton2, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbnBatchNo, RbnBatchNo_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbnProductionEnty, RbnProductionEnty_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RtpnMachineIdealHour, RtpnMachineIdealHour_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnDevEntry, RbtnDevEntry_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbnNpdProdEntry, RbnNpdProdEntry_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnPrdEntry, RbtnPrdEntry_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnDisAssemblyEntry, RbtnDisAssemblyEntry_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnCNCPrdEntry, RbtnCNCPrdEntry_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnMachine1, RbtnMachine1_Click, RbnProductionEntry, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnMaterialReturn, RbtnMaterialReturn_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnReturnToStore, RbtnReturnToStore_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnShearingPdrEntry, RbtnShearingPdrEntry_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnPartconvertion, RbtnPartconvertion_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnNpdProdEntry, RbtnNpdProdEntry_Click_1, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(ribtnGeneralMatReturn, ribtnGeneralMatReturn_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnODMachine, RbtnODMachine_Click_1, RbtnMachine, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnmachineCapacity, RbtnmachineCapacity_Click_1, ribbonSplitButton3, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(Rbtnmachineloadanalysis, Rbtnmachineloadanalysis_Click_2, ribbonSplitButton3, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnProductionPlanning, RbtnProductionPlanning_Click, ribbonSplitButton3, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnProdProcess, RbtnProdProcess_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(Rbtn_ProductionProcessCost, Rbtn_ProductionProcessCost_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnPendingProductionEntry, RbtnPendingProductionEntry_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnProdMasterReport, RbtnProdMasterReport_Click_1, RbtnMasterReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnBOMDetails, RbtnBOMDetails_Click_1, RbtnMasterReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnFgCoverage, RbtnFgCoverage_Click, RbtnMasterReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnBOMReport, RbtnBOMReport_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnProdSum1, RbtnProdSum1_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(rbtnJobCardDocRpt, rbtnJobCardDocRpt_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnGenReqReport, RbtnGenReqReport_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnRetstoreRpt, RbtnRetstoreRpt_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbnBnMaterialRequest, RbnBnMaterialRequest_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(rbtnJobcardOperationWiseDrawingDetails, rbtnJobcardOperationWiseDrawingDetails_Click, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnJobcardTrace, RbtnJobcardTrace_Click, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPrdSum2, RbtnPrdSum2_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(rbnbtnProSumm, rbnbtnProSumm_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnProdCard, RbtnProdCard_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(rbtnSlAllocation, rbtnSlAllocation_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnShearingProdSumm, RbtnShearingProdSumm_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnZigZagProductionSummary, RbtnZigZagProductionSummary_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbnJobcardStatus, RbnJobcardStatus_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnOpWiseProd, RbtnOpWiseProd_Click_1, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnProdRevReport, RbtnProdRevReport_Click_1, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(ribbonButton1, ribbonButton1_Click_1, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbnBnRequestVsissue, RbnBnRequestVsissue_Click_1, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbtnmach, Rbtnmach_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnProdrbt, RbtnProdrbt_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPartConvertionSummaryRpt, RbtnPartConvertionSummaryRpt_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnOperationWiseItemDetails, RbtnOperationWiseItemDetails_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPrdEntryIdleHoursReport, RbtnPrdEntryIdealHoursReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbn_FinalProductionReport, Rbn_FinalProductionReport_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnJobcardTraceability, RbtnJobcardTraceability_Click, RbtnSummaryReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbnJobcardPnd, RbnJobcardPnd_Click_1, RbtnPendingReport, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnCustomizedReport, RbtnCustomizedReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbn_ProductionEntryReports, Rbn_ProductionEntryReports_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbtnproddashboard, Rbtnproddashboard_Click, ribbonSplitButton4, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnOperatorWiseOp, RbtnOperatorWiseOp_Click, ribbonSplitButton4, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnMachineWiseProduction, RbtnMachineWiseProduction_Click, ribbonSplitButton4, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnJobpriority, RbtnJobpriority_Click, ribbonSplitButton4, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnprductionStageWse, RbtnprductionStageWse_Click, ribbonSplitButton4, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbn_PrdProcessCostReport, Rbn_PrdProcessCostReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
        }
    }

    public partial class FrmPurchaseMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Purchase");
            navigation.Add(RbtnMainGroup, RbtnMainGroup_Click_1, RbtnGroupMaster, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnSubGroup, RbtnSubGroup_Click_1, RbtnGroupMaster, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnItemMaster, RbtnItemMaster_Click_1, RbtnItem, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnItemApproval, RbtnItemApproval_Click_1, RbtnItem, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnItemTemplate, RbtnItemTemplate_Click, RbtnItem, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(rbtnItemMasterTemp, rbtnItemMasterTemp_Click, RbtnItem, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnVendorMaster, RbtnVendorMaster_Click_1, RbtnVendor, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnVendorApproval, RbtnVendorApproval_Click_1, RbtnVendor, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnVendorItemMapping, RbtnVendorItemMapping_Click, RbtnVendor, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnPricePanelApproval, RbtnPricePanelApproval_Click_1, RbtnVendor, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(rbnbtnsubConOpeMaping, rbnbtnsubConOpeMaping_Click_1, RbtnSc, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnSubPricePanel, RbtnSubPricePanel_Click_1, RbtnSc, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnServiceMaster, RbtnServiceMaster_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnItemConversion, RbtnItemConversionMap_Click, RbtnRM, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnGradeMaster, RbtnGradeMaster_Click, RbtnRM, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnStandard, RbtnStandard_Click, RbtnRM, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnWareHouseCat, RbtnWareHouseCat_Click, RbtnRM, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnWareHouse, RbtnWareHouse_Click, RbtnRM, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbnbtnColor, RbnbtnColor_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnSettingScreen, RbtnSettingScreen_Click_1, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnUnApproved, RbtnUnApproved_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnProductTypeVsSubmapping, RbtnProductTypeVsSubmapping_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnTermscondition, RbtnTermscondition_Click, Rbtnothers, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(Rbtn_Model, Rbtn_Model_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(rbtn_MaterialCategoryMaster, rbtn_MaterialCategoryMaster_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnMaterialMapping, RbtnMaterialMapping_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
            navigation.Add(RbtnPurchaseIndent, RbnbtnPurchaseindent_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(rbnbtnPurIndApprove, RbtnPurIndentApproval_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnSupplierEnquire, rbnbtnSuppEnq_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnSupplierQuotation, rbnbtnSuppQuot_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnQuotationCompare, RbnbtnSubConqutComp_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnBtnPOGST, RbnBtnPOGST_Click, RbtnSupplierPO, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnBtnSuppoAmdGST, RbnBtnSuppoAmdGST_Click, RbtnSupplierPO, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnSupplierApprove, RbtnSupplierApprove_Click, RbtnSupplierPO, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnPOschedule, RbtnPOschedule_Click, rbnbtnPOSchedule, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnPOscheduleAmd, RbtnPOscheduleAmd_Click, rbnbtnPOSchedule, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnPOScheduleApproval, RbnPOScheduleApproval_Click, rbnbtnPOSchedule, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RsbtnSubconPoGST, RsbtnSubconPoGST_Click, RbtnSubContractorPO, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RsbtnSubconPoAmdGST, RsbtnSubconPoAmdGST_Click, RbtnSubContractorPO, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnSCPoApprove, RbtnSCPoApprove_Click, RbtnSubContractorPO, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnbtnSubconposch, RbnbtnSubconposch_Click, rbnbtnSCSchedule, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RtnSCSchAmd, RtnSCSchAmd_Click, rbnbtnSCSchedule, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnSubConApproval, RbnSubConApproval_Click, rbnbtnSCSchedule, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnBtnMRP, RbtnMRP_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnRMMapping, RbtnRMMapping_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnPrintBarCode, RbtnPrintBarCode_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnServicePOGST, RbtnServicePOGST_Click_1, RbtnServicepo, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnSerPoAmd, RbtnSerPoAmd_Click, RbtnServicepo, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnMaterialPlanning, RbtnMaterialPlanning_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnCashExpenses, RbtnCashExpenses_Click, Rbtnnewscreens, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnPurindBud, RbtnPurindBud_Click, Rbtnnewscreens, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnGenerateBom, RbtnGenerateBom_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnMaterialRequirementsPlanning, RbtnPurchaseIndentMRP_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnPurchaseRpt, RbtnPurchaseRpt_Click, RbtnMasterReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnPurRevRpt, RbtnPurRevRpt_Click_1, RbtnMasterReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnPurIndent, RbtnPurIndent_Click_1, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RsbtnSupplierPo, RsbtnSupplierPo_Click_1, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RsbtnSupplierPoAmd, RsbtnSupplierPoAmd_Click_1, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RBTNSUPSCH, RBTNSUPSCH_Click_1, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(Rbn_SupSchAmd, Rbn_SupSchAmd_Click, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RsbtnSubcontractorPo, RsbtnSubcontractorPo_Click_1, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RsbtnSubcontractorPoAmd, RsbtnSubcontractorPoAmd_Click_1, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RBTNSCSCH, RBTNSCSCH_Click_2, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnScSchAmd, RbtnScSchAmd_Click, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbnServicePoRpt, RbnServicePoRpt_Click_1, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnCashReport, RbtnCashReport_Click, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnSupplierScheduleAmd, RbtnSupplierScheduleAmd_Click, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(rbuttonservicepoamd, rbuttonservicepoamd_Click, RbtnScreenPrintReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnPurchasebillvoucher, RbtnPurchasebillvoucher_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnSubPo, RbtnSubPo_Click_1, RbtnSummaryReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RBtnMRPReports, RBtnMRPReports_Click_1, RbtnSummaryReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtMinMaxStock, RbtMinMaxStock_Click_1, RbtnSummaryReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(Rbtnprodtypescrpt, Rbtnprodtypescrpt_Click_1, RbtnSummaryReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnIndent, RbtnIndent_Click, RbtnSummaryReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnComVsSupplier, RbtnComVsSupplier_Click_1, RbtnSummaryReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnScheduleSummaryReport, RbtnScheduleSummaryReport_Click, RbtnSummaryReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnSupPoPnd, RbtnSupPoPnd_Click_1, RbtnPendingReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(Rbn_PurIndentVsPoreport, Rbn_PurIndentVsPoreport_Click, RbtnPendingReport, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(CustomRpt, CustomRpt_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(Rbtnpurchasepending, Rbtnpurchasepending_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(ribbonButton1, ribbonButton1_Click_2, RibbontabReports, RbtbReports, RbnPurchase);
        }
    }

    public partial class FrmQualityCustomizedReporttMDI
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Quality");
            navigation.Add(RbtnDefectAnalysis, RbtnDefectAnalysis_Click, RbtnDefect, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnRejectionAnalysis, RbtnRejectionAnalysis_Click, RbtnDefect, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbnCustomerRejPPM, RbnCustomerRejPPM_Click, RbtnDefect, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(rbtnscinspratingreport, rbtnscinspratingreport_Click_1, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnScheVsGrn, RbtnScheVsGrn_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnLeakTest1, RbtnLeakTest1_Click, RbtnLeakTest, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnLeakTest2, RbtnLeakTest2_Click, RbtnLeakTest, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnLeakageTesk, RbtnLeakageTesk_Click, RbtnLeakTest, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnDyePenetRpt, RbtnDyePenetRpt_Click, RbtnDye, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnMAR, RbtnMAR_Click, RbtnMB, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RptnMARFlange, RptnMARFlange_Click, RbtnMB, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnFinalDim, RbtnFinalDim_Click, RbtnMB, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnSCDim, RbtnSCDim_Click, RbtnMB, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnWieldSeam, RbtnWieldSeam_Click, RbtnMB, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(Rbtn, Rbtn_Click, RbtnMB, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnVendorRating, RbtnVendorRating_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnInhousePPM, RbtnInhousePPM_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(Rbtn_QualityRatingRams, Rbtn_QualityRatingRams_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
        }
    }

    public partial class FrmQualityMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Quality");
            navigation.Add(rbnbtnIstrument, rbnbtnIstrument_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(rbnJig, rbnJig_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(rbnbtnGauge, rbnbtnGauge_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(tbtnReasonMaster, tbtnReasonMaster_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnItemSpecification, RbtnItemSpecification_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnformRElease, RbtnformRElease_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(RbtnFormReworkitemapping, RbtnFormReworkitemapping_Click, RgrpOrderProcessMaster, ribbonTab1, RbnQuality);
            navigation.Add(rbnbtnCaliEntry, rbnbtnCaliEntry_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbnSuppRecInsp, RbnSuppRecInsp_Click, RbnInspection, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbnReceivingInspection, RbnReceivingInspection_Click, RbnInspection, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbnSubcontractorInspection, RbnSubcontractorInspection_Click, RbnInspection, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbnFinalInspection, RbnFinalInspection_Click, RbnInspection, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnBtnInProcess, RbtnBtnInProcess_Click, RbnInspection, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnBtnMatRetInsp, RbtnBtnMatRetInsp_Click, RbnInspection, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(rbnSalesRetInsp, rbnSalesRetInsp_Click, RbnInspection, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbBtnMatRetInsp, RbBtnMatRetInsp_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(rbtnSalesRetInsp, rbtnSalesRetInsp_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnScrapApp, RbtnScrapApp_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnFlashReport, RbtnFlashReport_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnInternalInspection, RbtnInternalInspection_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnFlashRptSC, RbtnFlashRptSC_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(rbnBtnStnInwardInspection, rbnBtnStnInwardInspection_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(rbtnPredeliveryinsp, rbtnPredeliveryinsp_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnFrmCustomerComplaint, RbtnFrmCustomerComplaint_Click, RbnComplaint, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnFrmCustomerComplaintApproval, RbtnFrmCustomerComplaintApproval_Click, RbnComplaint, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnCustCompRep, RbtnCustCompRep_Click, RbnComplaint, RgrpOrderProcessTransaction, ribbonTab2, RbnQuality);
            navigation.Add(RbtnQuality, RbtnQuality_Click_1, RbtnMasterReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnSupplier, RbtnSupplier_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnSubContractor, RbtnSubContractor_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnFinalInspReport, RbtnFinalInspReport_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnInProcessInspection, RbtnInProcessInspection_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(rbtnreinsprpt, rbtnreinsprpt_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtSupplierInspectionReport, RbtSupplierInspectionReport_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtInspectionPendingReport, RbtInspectionPendingReport_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtRetInsReport, RbtRetInsReport_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(rbtnbtnSCIns, rbtnbtnSCIns_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnCustomerInspectinReport, RbtnCustomerInspectinReport_Click_1, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnFlashNew, RbtnFlashNew_Click, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnCaliEntry, RbtnCaliEntry_Click, RbtnScreenPrintReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtQSummaryReport, RbtQSummaryReport_Click, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbnMatRetInspSummary, RbnMatRetInspSummary_Click, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnCalibrationReport, RbtnCalibrationReport_Click_1, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnPPM, RbtnPPM_Click_1, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(rbnbtnQualityRating, rbnbtnQualityRating_Click_1, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnScrapReport, RbtnScrapReport_Click_1, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnQualityRating, RbtnQualityRating_Click, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnPDIReport, RbtnPDIReport_Click, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnRejectionAndReworkSummaryReport, RbtnRejectionAndReworkSummaryReport_Click, RbtnSummaryRep, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(rbnbtnInspending, rbnbtnInspending_Click_1, RbtnPendingReport, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnCustomizedReport, RbtnCustomizedReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnReport, RbtnReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
        }
    }

    public partial class FrmRandMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "R&D");
            navigation.Add(tbtnItemSpeci, tbtnItemSpeci_Click, RgrpOrderProcessMaster, ribbonTab1, RbnRandD);
            navigation.Add(RbtnFlowProcess, RbtnFlowProcess_Click, RgrpOrderProcessMaster, ribbonTab1, RbnRandD);
            navigation.Add(rbnbtnOperation, rbnbtnOperation_Click, RgrpOrderProcessMaster, ribbonTab1, RbnRandD);
            navigation.Add(rbnbtnBOM, rbnbtnBOM_Click, RgrpOrderProcessMaster, ribbonTab1, RbnRandD);
            navigation.Add(rbnbtnMould, rbnbtnMould_Click, RgrpOrderProcessMaster, ribbonTab1, RbnRandD);
            navigation.Add(rbnbtnFlowApp, rbnbtnFlowApp_Click, RgrpOrderProcessMaster, ribbonTab1, RbnRandD);
            navigation.Add(rbnbtnPurchIndent, rbnbtnPurchIndent_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnSupplierEnq, rbnbtnSupplierEnq_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnSupQuot, rbnbtnSupQuot_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnSuppPO, rbnbtnSuppPO_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnSuppPOAmd, rbnbtnSuppPOAmd_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnPOSchedule, rbnbtnPOSchedule_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnPOAmdSch, rbnbtnPOAmdSch_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnSupGRN, rbnbtnSupGRN_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnSuppInsp, rbnbtnSuppInsp_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnJobOrder, rbnbtnJobOrder_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(tbnbtnJobCard, tbnbtnJobCard_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnJobInitNote, rbnbtnJobInitNote_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnRandD);
            navigation.Add(rbnbtnPurIndent, rbnbtnPurIndent_Click, RgrpOrderProcessReport, ribbonTab3, RbnRandD);
            navigation.Add(rbnbtnPORpt, rbnbtnPORpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnRandD);
        }
    }

    public partial class FrmSalesCustomizedReporttMDI
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Marketing");
            navigation.Add(RbtnInvoiceAutoRpt, RbtnInvoiceAutoRpt_Click, RbtnInvoice, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnInvoiceBillSystem, RbtnInvoiceBillSystem_Click, RbtnInvoice, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnCustomerReceipt, RbtnCustomerReceipt_Click, RbtnInvoice, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnDebitTallyReport, RbtnDebitTallyReport_Click, RbtnInvoice, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnInvoiceBellows, RbtnInvoiceBellows_Click, RbtnInvoice, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnInvoceAsnNoReport, RbtnInvoceAsnNoReport_Click, RbtnSplitInvoicePadma, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnSalesAudit, RbtnSalesAudit_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnInternalWORpt, RbtnInternalWORpt_Click, RbtnInterWO, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
        }
    }

    public partial class FrmStoresCustomizedReporttMDI
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Stores");
            navigation.Add(RbtnBankSatementUma, RbtnBankSatementUma_Click, RbtnBankStatement, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnBankStatementCppl, RbtnBankStatementCppl_Click, RbtnBankStatement, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnBankSivasakthi, RbtnBankSivasakthi_Click, RbtnBankStatement, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnBankRams, RbtnBankRams_Click, RbtnBankStatement, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(rbtnstockvaluesreport, rbtnstockvaluesreport_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnDvVSGrnRpt, RbtnDvVSGrnRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(RbtnWorkInStock, RbtnWorkInStock_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
            navigation.Add(Rbtn_RmStockNew, Rbtn_RmStockNew_Click, RgrpOrderProcessReport, ribbonTab3, RbnQuality);
        }
    }

    public partial class FrmStoresMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Stores");
            navigation.Add(RbtnOpeningStock, RbtnOpeningStock_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbBtnJobCardOpen, RbBtnJobCardOpen_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(rbtnItemRecon, rbtnItemRecon_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbtnFinalRecon, RbtnFinalRecon_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbtnPartRecon, RbtnPartRecon_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbtnScRecon, RbtnScRecon_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbtnSCOpenStk, RbtnSCOpenStk_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbtnIssueRecon, RbtnIssueRecon_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbtnCustRecon, RbtnCustRecon_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbtnCustOpen, RbtnCustOpen_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(ribBtnScrapRec, ribBtnScrapRec_Click, RgrpPurchaseMaster, ribbonTab1, RbnStores);
            navigation.Add(RbnGateInward, RbtnGateInward_Click, RsbnGate, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbnGateOutWard, RbnGateOutWard_Click, RsbnGate, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnPendingCustDcNo, RbtnPendingCustDcNo_Click, RsbnGate, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(rbtnDirectGateInward, rbtnDirectGateInward_Click, RsbnGate, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnSubcontractorDC, RbtnSubcontractorDC_Click_1, Dc, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnReturnableDC, RbtnReturnableDC_Click_1, Dc, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnscwithoutJobcard, RbtnscwithoutJobcard_Click, Dc, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnCustomerGRN, RbtnCustomerGRN_Click_1, RbtnGrn, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnSupplierGRN, RbtnSupplierGRN_Click_1, RbtnGrn, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnSubcontractorGRN, RbtnSubcontractorGRN_Click_1, RbtnGrn, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnReturnableGRN, RbtnReturnableGRN_Click_1, RbtnGrn, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnProductionGrn, RbtnProductionGrn_Click_1, RbtnGrn, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnMDA, RbtnMDA_Click, RbtnGrn, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(rbtnScgrnwithoutjobcard, rbtnScgrnwithoutjobcard_Click, RbtnGrn, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnSTNIn, RbtnSTNIn_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnStoresInward, RbtnStoresInward_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnStockJournal, RbtnStockJournal_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbnStockOutwardNote, RbnStockOutwardNote_Click, RbnStock, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbnStockInwardNote, RbnStockInwardNote_Click, RbnStock, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnStockTransferWC, RbtnStockTransferWC_Click, RbnStock, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnInOutdetails, RbtnInOutdetails_Click, RbnStock, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnStockStatement, RbtnStockStatement_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnProductionRequest, RbtnProductionRequest_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbnReworkMatIssue, RbnReworkMatIssue_Click, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnMaterialIssue, RbtnMaterialIssue_Click_1, RbtGenIssue, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnGeneralIssue, RbtnGeneralIssue_Click_1, RbtGenIssue, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnDisAssemblyIssue, RbtnDisAssemblyIssue_Click, RbtGenIssue, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnNestling, RbtnNestling_Click, RbtGenIssue, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnFinalPrdIssue, RbtnFinalPrdIssue_Click, RbtGenIssue, RgrpOrderProcessTransaction, ribbonTab2, RbnStores);
            navigation.Add(RbtnGateInwardReport, RbtnGateInwardReport_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnBtnScDcReport, RbnBtnScDcReport_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnRetDcReports, RbtnRetDcReports_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnbtnSupGrnReports, RbnbtnSupGrnReports_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnBtnScGrnReports, RbnBtnScGrnReports_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnBtSCustGrnReports, RbnBtSCustGrnReports_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnBtnRetGrnReports, RbnBtnRetGrnReports_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnProdReqRpt, RbtnProdReqRpt_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RBtnProdGRNRpt, RBtnProdGRNRpt_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtStockInwardReport, RbtStockInwardReport_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnStnReport, RbtnStnReport_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnGeneralIssReport, RbtnGeneralIssReport_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtSubcontractorStockReport, RbtSubcontractorStockReport_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnIssueStock, RbBtnIssueStock_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnMDAreport, RbtnMDAreport_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnIssueSlip, RbtnIssueSlip_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnSupplierGrnSummary, RbtnSupplierGrnSummary_Click_1, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnSupplierGrnSummary, RbBtnSupplierGrnSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnSCDcSummary, RbBtnSCDcSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnScGrnSummary, RbBtnScGrnSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnCustGrnSummary, RbtnCustGrnSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RBtnStockSummary, RBtnStockSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnStockValue, RbtnStockValue_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RBtnGateInwardSummary, RBtnGateInwardSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnGateOutwardRpt, RbtnGateOutwardRpt_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnStockValueWeight, RbnStockValueWeight_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnSubContractorDCVsGrn, RbnSubContractorDCVsGrn_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnReturnableDcSumm, RbnReturnableDcSumm_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnRetDcGrnReport, RbnRetDcGrnReport_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnCustGRNVSDCSummary, RbtnCustGRNVSDCSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnPoVsGrnPnding, RbBtnPoVsGrnPnding_Click_1, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnBtnMatIss, RbnBtnMatIss_Click_1, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnGenlMatReq, RbtnGenlMatReq_Click_1, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnFrmGenMatIssue, RbtnFrmGenMatIssue_Click_1, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnFrmGenMatVsIssue, RbtnFrmGenMatVsIssue_Click_1, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnPoVsGrnAgeingReport, RbtnPoVsGrnAgeingReport_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnScheVsGRNPend, RbtnScheVsGRNPend_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnScheVsDc, RbtnScheVsDc_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnVendorScheSummary, RbtnVendorScheSummary_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnInventoryReport, RbtnInventoryReport_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(Rbtn_FinalProductIssueReport, Rbtn_FinalProductIssueReport_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(rbtnGateInwardStatusRpt, rbtnGateInwardStatusRpt_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(Rbtn_SubcontractorVsGrnDetails, Rbtn_SubcontractorVsGrnDetails_Click, RbBtnStoresSummaryReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(rbnGateInwardPending, rbnGateInwardPending_Click, rbtnPendingReports, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnSupGrnPendingRepots, RbnSupGrnPendingRepots_Click, rbtnPendingReports, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RBtnSCGrnPendingReport, RBtnSCGrnPendingReport_Click, rbtnPendingReports, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RBtnSCDCPendingReport, RBtnSCDCPendingReport_Click, rbtnPendingReports, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnOutwardPendRpt, RbtnOutwardPendRpt_Click, rbtnPendingReports, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtStockDetailsReport, RbtStockDetailsReport_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnBtOverallStockValue, RbnBtOverallStockValue_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtInoutdetailsRpt, RbtInoutdetailsRpt_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnJobCardWise, RbtnJobCardWise_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnSTInOut, RbtnSTInOut_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtGrnWiseStockRbt, RbtGrnWiseStockRbt_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(Rbtnopeningstokcreport, Rbtnopeningstokcreport_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnBankStatement, RbtnBankStatement_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(Rbtnoperwisestockrpt, Rbtnoperwisestockrpt_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnItemStockVsStagewisereport, RbtnItemStockVsStagewisereport_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnOverallTransactionItemwiseTracking, RbtnOverallTransactionItemwiseTracking_Click, RbtnSummStock, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnBtnOverallStockValue, RbnBtnOverallStockValue_Click, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnItemLedger, RbBtnItemLedger_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(rbnIssueLedger, rbnIssueLedger_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnPartLedger, RbBtnPartLedger_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbBtnScLedger, RbBtnScLedger_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnFgStockLedger, RbnFgStockLedger_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnCustLedger, RbnCustLedger_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbnScrapLedger, RbnScrapLedger_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnCustomerGrnVsDc, RbtnCustomerGrnVsDc_Click, RbBtnLedger, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnCustomizedReport, RbtnCustomizedReport_Click, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnSalesPending, RbtnSalesPending_Click, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(rbtnScReturnableCopyReport, rbtnScReturnableCopyReport_Click, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(ribbonButton3, ribbonButton3_Click, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(RbtnProductionLabelRpt, RbtnProductionLabelRpt_Click, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
            navigation.Add(SupplierLabelRpt, SupplierLabelRpt_Click, RbtnScreenPrintReport, RgrpStoresReport, ribbonTab3, RbnStores);
        }
    }

    public partial class FrmTaskMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Task");
            navigation.Add(RbtnTaskEntry, RbtnTaskEntry_Click, RgrpPurchaseMaster, ribbonTab1, RbnPurchase);
        }
    }

    public partial class frmToolMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Project");
            navigation.Add(RbtnToolMaster, RbtnToolMaster_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnToolFamily, RbtnToolFamily_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnBreakDownReq, RbtnBreakDownReq_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnBreakDownTool, RbtnBreakDownTool_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnBOMTemplate, RbtnBOMTemplate_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnItemMasterTemplate, RbtnItemMasterTemplate_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnItemMasterDrawingUpload, RbtnItemMasterDrawingUpload_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnGenerateBOM, RbtnGenerateBOM_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnDraRntnItemDrawingApp, RbtnDraRntnItemDrawingApp_Click, ribbonGroup1, ribbonTab1, RbnOrderProcess);
            navigation.Add(RbtnToolInternalwono, RbtnToolInternalwono_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnToolBom, RbtnToolBom_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnToolFlowprocess, RbtnToolFlowprocess_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnToolMatRequest, RbtnToolMatRequest_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnToolMatissue, RbtnToolMatissue_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnToolProductionEntry, RbtnToolProductionEntry_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnMatCost, RbtnMatCost_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnMachineCost, RbtnMachineCost_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnPoAlternateMap, RbtnPoAlternateMap_Click, ribbonGroup2, ribbonTab2, RbnOrderProcess);
            navigation.Add(RbtnToolHistoryRpt, RbtnToolHistoryRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnToolProdSumyRpt, RbtnToolProdSumyRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnToolFlowprocReport, RbtnToolFlowprocReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnItemVsStageWiseReport, RbtnItemVsStageWiseReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rtbnkush, Rtbnkush_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(Rbtnmanprocess, Rbtnmanprocess_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnItemDrawRpt, RbtnItemDrawRpt_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnItemmasterDrawingReport, RbtnItemmasterDrawingReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnPtrReport, RbtnPtrReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
            navigation.Add(RbtnToolBomReport, RbtnToolBomReport_Click, RgrpOrderProcessReport, ribbonTab3, RbnOrderProcess);
        }
    }

    public partial class FrmUserProfileMDInew
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (IsDisposed || splitContainer1.IsDisposed) return;
            var navigation = new ScreenNavigation(this, splitContainer1, "Personal profile");
            navigation.Add(RbnLeaveRequest, RbnLeaveRequest_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnLoanRequest, RbnLoanRequest_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(spRequest, RbnOTRequest_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbtnODRequest, RbtnODRequest_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnRwsignationForm, RbnRwsignationForm_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnbtnChangePassword, RbnbtnChangePassword_Click, ribbonGroup1, ribbonTab2, RbnPurchase);
            navigation.Add(RbnPaySlipReport, RbnPaySlipReport_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnAttendance, RbtnAttendance_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbnbtnApprovalStatus, RbnbtnApprovalStatus_Click, RibbontabReports, RbtbReports, RbnPurchase);
            navigation.Add(RbtnLeaveReqRpt, RbtnLeaveReqRpt_Click, RbtnScreenPrintout, RibbontabReports, RbtbReports, RbnPurchase);
        }
    }

    internal static class ScreenKeywords
    {
        // Only suggest a module here. Actual command names come from a loaded ribbon.
        internal static string For(string module)
        {
            switch (module)
            {
                case "Order process": module = "Marketing"; break;
            }
            switch (module)
            {
                case "Accounts": return "Account Category | Group Header | Sub Group | Account Creation | Account Master | Changing Sub Group | Change Sub Group | Cost Category" +
                    " | " + "Cost Center Category | Cost Center | SubCategory | Sub Category | Bank | Bank Master | Cash | Cash Bank" +
                    " | " + "Cheque Book | Depreciation | State | TDS Category | TDS | Location | Tax Group | Tax" +
                    " | " + "Tax Master | Income Tax | Service Tax Abatement | BRS (Opening) | Ledger Mapping | PayrollJV Mapping | Bank Payments | Bank Payment" +
                    " | " + "Cash Payments | Cash Payment | Bank Receipt | Cash Receipts | Cash Receipt | Purchase Bill | Asset Journal | Expense Journal" +
                    " | " + "Import Purchase Bill Entry | Import Purchase Bill | General Journal | Purchase Bill Entry | Purchase Bill(GST) | Expense Journal GST | Import Purchase Bill GST | Purchase Bill Approval" +
                    " | " + "PurchaseBillApproval | Credit Note | Debit Note | Contra Entry | Contra | Reconciliation Statement | Reconciliation | MIS Analysis of BRS" +
                    " | " + "MIS BRS | Payroll JV | Payroll System JV | Employee IT Planning | IT Planning | Closing Stock | Closing Stock Updation | Account Year Transfer" +
                    " | " + "Cheque Release | Opening | Abstract | Trail Balance Abstract | Detailed | Trail Balance Detailed | Ledger Abstract | Ledger Detailed" +
                    " | " + "Voucher Bank Payment | Voucher Cash Payment | Voucher Bank Receipt | Voucher Cash Receipt | Debit Note Report | Credit Note Report | Debit Note Invoice | Expense Journal Report" +
                    " | " + "General Journal Report | Asset Journal Report | Purchase Bill Report | Import Purchase Bill Report | Contra Report | Purchase Bill Voucher | Adjuster Details | PayrollJVReport" +
                    " | " + "Sales Register | Purchase Register | Cenvat Register | Service Input Credit | Audit Balance Sheet | Profit and Loss | Receivable | Outstanding Receivable" +
                    " | " + "Payable | Outstanding Payables | Outstanding For Other Accounts | Other Accounts | Asset | Asset Report | Cost Center Report | Debit Note Pending" +
                    " | " + "Debit Pending Report | BRS | TDS Details | Day Book | Service Payable | Cash Flow | Un-Assigned Ledger | Unassigned Report" +
                    " | " + "Purchase Bill Pending | PurchaseBill Pending | Purchase Bill Tally Summary | Tally Purchase | GST Online Returns | Group Wise Summary | GRN Summary With Bill Date | GRN Summary ReportA" +
                    " | " + "GST Online Returns For Sales | GST Online Returns For Purchase | GSTR-3B | GSTR | Bill Type | Non Accounts Purchase Bill | Purcahse Bill Approval | Non Accounts Purcahse Bill Approval" +
                    " | " + "Payment | Payments | Receipt | Receipts | Non Accounts Credit Note | Non Accounts Debit Note | Purchase Register GST | Purchase For Auditor Format" +
                    " | " + "Auditor Purchase Format | Out Satnding Remainder | OutSatndingRemainder | Out Standing Ageing | Outstanding Ageing | Customer Receipt Report | Payment Report | Receipt Sumary" +
                    " | " + "Receipt Sumary Report | GRN Summary Report | SC_IncomingGST | SCOutcomingGST | Tally Sales Register | Tally Payment Details | Tally Purchase Register | Receipt Report";
                case "Admin": return "Grade | Division | Department | Designation | Employee Type | Employee Category | Employee | User Creation" +
                    " | " + "Module Details | Encryption | Settings Screen | Setting Screen | Client Master | Role Master | Reset Password | ResetPassword" +
                    " | " + "Mail Process | Approval Setup | Approval Value Wise | Roll Master | Roll Master Report | Table Details | IAFT Documents";
                case "Budget": return "Budget Main Group | Budget Group | Budget Sub Group | Record Details | Budget Proposal | Costcenter Vs Expense | Cost Center Vs Expense | Budget Mapping" +
                    " | " + "Ledger Mapping";
                case "Costing": return "Customer | Customer Master | Vendor | Vendor Details | Customer Group Master | Product Family | Product  Price | Product Price" +
                    " | " + "Competitor Price | Competitor Price Details | UOM | Material Category | Material Specification | Material | Material Master | Costing BOM" +
                    " | " + "BOM New | General Standard | Raw Material Price Standard | Raw Material Price Standards | Bill of Process | Operation | Work Center Category | WorkCenter Category" +
                    " | " + "Work Center | Tool Setup Standard | Tool Setup Standards | Process Wise Subcontract Process Cost-External | Transport Cost | Process Cost Std-Transport | Packing Cost | Quotation Preparation" +
                    " | " + "Raw Material Opening Qty | Other Material Opening Qty | Department | Department Master | Customer Supplies | Customer Schedule Costing | Main Group | Main Group Costing" +
                    " | " + "Sub Group | Sub Group Costing | Party Expense Upload | Assign Costing Head | Cash Entry | Accounts Expenses Manual Entry | Account Expense(Manual) | Other Income Upload" +
                    " | " + "Customer Return Upload | Customer Return | Profit And Loss | Profit   Loss | Product Cost | Cost Controller First Level | Cost Level 1 Report | Cost Level 2 Report" +
                    " | " + "Material Consumption | Material Consumption Report";
                case "Dashboard": return "Sales Dashboard | Enquiry Dashboard | Purchase Pending | Stores Pending | Production Dashboard | Operator Wise Dashboard | Machine Wise Production | Job Priority";
                case "GST taxation": return "Annexure I | Annexure I Report | Annexure II | Annexure II Report | CST Purchase Annexure 1A | RG 1 | ER1 | RG1 Consolidated" +
                    " | " + "GST Online Returns For Sales | GST Online Returns | GST Online Returns For Purchase | GSTR-3B | GSTR | SC Incoming GST | Sc Inward | SC Outcoming GST" +
                    " | " + "Sc Outward | ITC - 4 | VAT Arrival | Annexure III | RG23C | RG23A I | RG 23 A II | RG23CII" +
                    " | " + "PLA";
                case "Payroll": return "CompanyProfile | Interview Factors | TermsAndCondition | Terms and Condition | Apprasial Factor | Assesment Factor | Confidential | Assesment Confidential" +
                    " | " + "Exit Questionaries | Call Letter | InterviewProcess | Offer Letter | Joining Letter | Confirmation letter | Confirmation Letter | Induction Program" +
                    " | " + "Performance Appraisal | Service Certificate | COMFIRMATION LETTER | JOINING LETTER | SERVICE CERTIFICATE | INDUCTION PROGRAM | INTERVIEW PROCESS | PERFORMANCE APPRAISAL" +
                    " | " + "Grade | Division | Department | Designation | Employee Type | Employee Category | Employee | Contract Worker" +
                    " | " + "Employee Location Maping | Employee Location Mapping | Skill Master | Skill Update | Skill Matrix Report | Employee Operation Mapping | EmployeeMasterUpload | Leave Calendar" +
                    " | " + "Leave Settings | Non Working Saturday | Approval Master | Pay Element | Pay Slip Order | Element Calculation | Leave Opening | Pay Element Mapping" +
                    " | " + "Shift Master | Rotational Shift Allocation | Rotational Shift Change | Element Condition | Mobile Details | Rule Engine | Leave EnCashment | Attendance Punch Report" +
                    " | " + "Attendance Punch Report Transfer | Program Master | OT Monthly Wise | SalaryProcessManual | OT Employee Wise | OTWagesReport | Weekly Split | WeeklySplit" +
                    " | " + "WeeklySlipSummary | Leave Request | Permission Form | Permission Approval | Leave Request Approval | OD Request | OD Approval | Attendance Details" +
                    " | " + "IN / OUT Details | OT Form | Attendance Change | Attendance | Salary Manual Entry | Salary Process | Loan Request | Loan Approval" +
                    " | " + "Loan Splitup | Loan Calculation | LOP Calculation | OT Estimation | OT Allocation | OT Confirmation | OT Calculation | OverTime Calculation" +
                    " | " + "Batta Updation | Mobile Dedution | Mobile Deduction | LWF | LWF1 | Bonus Details | Reimbursement Details | Arrear Details" +
                    " | " + "Full And Final Settlement | Final Settlement | Resignation Form | Resignation Approval | LTA | Contractor Rate Card | WorkOrder Contractor | FoodDeduction" +
                    " | " + "Food Deduction | SalaryPay | SalaryProcessTrial | Pay Slip | ESI Report | PF Report | PT Report | Punch Report" +
                    " | " + "Salary Process Report | Employee CTC | Salary Statement | Form 1 - Register Of Workman | Form 15 - Register Of Leave with wages | Form 15 - Register Of Leave with Wages | Form 25 - Muster Roll | Form D - Equal Remuneration Act" +
                    " | " + "Wages Register - Wages Act | Form 9 | Form 19 | Form 13 | Form 10C | Loan Outstanding Reports | Punch Change Reports | Arrear Process Report" +
                    " | " + "LWF Report | Employee Joining Details | Employee Join Details | Employee Birthday Details | Leave Calender | Bonus Details Report | Employee Mobile Details | Mobile Details Report" +
                    " | " + "Approval Status Report | Approval Status | OT Allocation Report | Leave Balance | Rotational Shift Report | Employee Details | Payslip | Employee Payslip" +
                    " | " + "ESI | Employee ESI | PF | Employee PF | Employee Attendance | Employee Salary Statement | TDS Report | TDSNEWReport" +
                    " | " + "Pay Element Mapping Report | Salary Process Detailed Report | Salary Process Details Report | Salary Comparision Report | Salary Comparision ReportSalary Process Details Report | PayMode | Pay Mode | Employee Meal Count" +
                    " | " + "Food Deduction Rpt";
                case "Maintenance": return "Maintenance Item | Maintenance Category | Check List | Check List Mapping | Spare Mapping | Maintenance Reason | MTTR/MTBR Target | Meter Reading Rate Change" +
                    " | " + "Maintenance Schedule | Employee Assinging | Assignment Confirmation | Break Down Requisition | Break Down Maintenance | Break Down Maintenance Acknowldege | Maintenance Planning | Maintenance ScheduleNew" +
                    " | " + "Maintenance Plan Confirmation | Meter Reading | Meter Reading Details | Available Maintenance MTBF | Machine History Card | Machine Graphical | Machine Graphical Report | Maintenance Schedule Confirmation" +
                    " | " + "Maintenance Report | Maintenance History | Maintenance History Report | Master List Of Maintenance Item | Master List Of Maintenance Item Report | Check List Report | Master Of Critial Spares | Spare Report" +
                    " | " + "Prevent maintenance Check list | Prevent Report | Availability MTTR | AvailabilityMTTR | Overall Equipment Efficiency | OEE Report | Meter Reading Reports | Break Down Summary" +
                    " | " + "BreakDown Summary Details | MTBF | MTBF Details | UP Time | UP Time Details | Break Down | Break Down Rpt | Break Down Maintanence";
                case "NPD": return "Part Master | CFT | Feasibility Review | APQP | Risk Analysis | Order Review Check List | Process Input | NETG" +
                    " | " + "Team Feasibility | Special Characteristics | Product and Process Characteristics | Packing Standard | Characteristic Matrix | PFMEA | PLCP | SPCL" +
                    " | " + "Measurement System Analysis Plan | Process Validation | Operation Standard | PFMEA REPORT | FMEAREP | Packing Evaluation | APQP Measurable | Things Gone Right" +
                    " | " + "Quality Planning TimeOff | PLCP Approval | QPS Approval | Part Sub Warrant | PPAP | PPAP CheckList | RFQ | RFQ Main" +
                    " | " + "RFQ Approval | RFQ Report | MSA | BOM | Moulding Specification | Documentation | Product Quality | Timing Plan Tooling and Guages" +
                    " | " + "Quality Control | Industrial Rubber Products | Laboratory Quality Manual | Customer Specific Requirements | Customer Satisfaction";
                case "Marketing": return "Area | State | Location | Customer | UOM | Field Force | MFG Location | Currency" +
                    " | " + "Discount | Bank Details | Customer Bank Details | HSN | Tariff | Block Master | Chain Store | Sales Hierarchy" +
                    " | " + "Sales Structure | Incentive Details | Discount Structure | Customer Vs Item Mapping | Customer Group Master | Business Vertical | Feasibility Study | Cost Estimation" +
                    " | " + "Contract Review | Contract Review123 | Cost Category | Family Mapping | Category | Feasibility | Certification List | Certification" +
                    " | " + "Item Specification | Category Master | Customer Vs Not Sale Item Mapping | Document Master | Customer Vs Document | Enquiry | Customer Enquiry | Enquiry Assigning" +
                    " | " + "Customer Enquiry Assigning | Part Master | Feasibility Review | CostEstimationNew | Quotation | Customer Quotation | Quotation Approval | Approval Reverse Process" +
                    " | " + "Approva lReverse Process | Enquiry BOM | Enquiry Bom | Enquiry Flow process | Enquiry Flow Process | Work Order GST | Customer Work Order GST | Work Order Amendment GST" +
                    " | " + "Customer Work Order Amendment GST | Work Order GST And Amendment GST Approval | Work Order Approval | Order Acceptance | Schedule | Customer Schedule | Schedule Amendment | Customer Schedule Amendment" +
                    " | " + "Schedule and Amendment Approval | Schedule Approval | Tentative Schedule | Despatch Plan | Invoice Pending Details | Despatch Plan Upload | Despatch Plan Release Note | Delivery Challan" +
                    " | " + "Invoice GST | Sales Return GST | Sales Return | Sale Classfication | Purchase Return | Invoice Approval | JSON Invoice | Despatch Failure" +
                    " | " + "Hundi Grn Entry | Hundi GRN Entry | Export Invoice | ARE 1 Entry | ARE 1 | CT3 Entry | Packing Slip | Design Register" +
                    " | " + "Design Approval | Sales Master Report | Customer Work Order Report | Customer Work Order Amendment Report | Customer Schedule Report | Customer Schedule Amendment Report | DCDetails | DespatchPlan Report" +
                    " | " + "Factory Invoice | Export Invoice Report | Export Packing Slip | Packing Slip Report | ARE | ARE Report | Packing List | Order Review" +
                    " | " + "Order Review Report | SalesReturnCR | CostEstimation | Work Order Report | Monthly Schedule Summary | Delivery Challen | DC Report | Invoice" +
                    " | " + "Invoice Report | Part Vs Sales | Hundi GRN | HundiGRN Reports | Summary For HSN | Enquiry Aging | Enquiry Aging Report | Machine Status" +
                    " | " + "Machine Status Report | Enquiry Summary Report | Quotation Summary | Quotation Summary Report | Tentative Sch Report | Enquiry Summary | EnquiryRpt | Quotationrpt" +
                    " | " + "Despatch Failure Report | Sales Return Report | Pending Work Order For Invoice Details | Pending Work Order For Invoice | Schedule Vs Despatch Plan Pending | Schedule Vs Despatch Plan | Enquiry Vs Quotation Pending | Enquiry Quotation Pending" +
                    " | " + "Hundi Grn Pending | HundiGrn PndRpt | Outstanding Bills | SAC DashBoard | SACDashBoardRpt | Sales Top Part | GRNTopPart | Invoice Top Customer" +
                    " | " + "Invoice Top Customer Report | Invoice Top Part | Invoice Top Part Report | Sales Graphical | Sales Summary Report | Invoice Item Graph | Graphical | GraphicalReport" +
                    " | " + "FG Target Vs Actual Coverage | FGTargetVsActual | Sales Analysis | Custom Built | Customized Report | Sales Dashboard | Turnover  Costing | Turnover   Transport Cost Report" +
                    " | " + "Enquiry Dashboard | Production Plan | Sales DashBoard | E-Invoice | Ebilling | E-Way Bill | Invoice Auto Report | Invoice Auto report" +
                    " | " + "Invoice Bill System | Customer Receipt | Debit Note Tally | Debit Note Tally Report | Invoice Report Bellows | Padma Invoice ASNNO | PadmaInvoiceASNNOReport | Part Wise Sales Audit" +
                    " | " + "Part Wise Sales Audit Report | Internal Work Order | Internal Wo Rpt";
                case "Purchase": return "Purchase Order Average Rate | PO AverageRate | Main Group | Sub Group | Item Details | Item Master | Item Approval | Item Master Temp" +
                    " | " + "Item Master Drawing | Vendor Details | Vendor Master | Vendor Approval | Vendor Vs Item Mapping | Vendor Item Mapping | Price Panel Approval | PricePanel Approval" +
                    " | " + "SubContractor Vs Operation Mapping | Subcon Vs OperationMapping | Subcontractor Price Panel Approval | Subcon Pricepanel Approval | Service Master | Item Conversion | Grade | Grade Master" +
                    " | " + "Standard | Workcenter Category | Workcenter | Color | Color Master | Setting Screen | SettingScreen | UnApproved Vendor" +
                    " | " + "UnApproved Vendor Mapping | Product Type Wise SubContractor Operation Mapping | ProductTypeVsSubmapping | Terms And Conditions | Terms    Condition | Model | Material Category Master | Material Mapping" +
                    " | " + "Purchase Indent Note | Purchase Indent Approval | Supplier Enquiry | Supplier Quotation | Quotation Comparission | Quotation Comparison | Supplier Purchase Order GST | Purchase Order GST" +
                    " | " + "Supplier Purchase Order Amendment GST | PO Amendment GST | Supplier Purchase Order GST And Amendment GST Approval | Supplier Po Approval | Supplier Purchase Order Schedule | PO Schedule | Supplier Purchase Order Schedule Amendment | PO Schedule Amendment" +
                    " | " + "Supplier Purchase Order Schedule And Schedule Amendment Approval | Purchase Schedule Approval | Subcontractor Purchase Order GST | Sub Contractor PO GST | Subcontractor Purchase Order Amendment GST | SubCon PO Amendment GST | SubContractor Purchase Order GST And  Amendment GST Approval | SubContractor Po Approval" +
                    " | " + "Subcontractor Purchase Order Schedule | SubContractor PO Schedule | Subcontractor Purchase Order Schedule Amendment | SubCon Po Schedule Amendment | Material Requirements Planning | Material Requirement Plan | RM Mapping | RMMapping" +
                    " | " + "Print BarCode | Service Purchase Order GST | Service Purchase Order GST Amendment | Service Purchase Order Amendment | Material Requirement Planning (MRP) | Material Planning | Cash Expenses | PRF" +
                    " | " + "Purchase Indent Note Budget | Generate BOM | Purchase Master | Purchase Master Report | Revision Details | Purchase Revision Report | Purchase Indent | Purchase Indent Report" +
                    " | " + "Supplier PO Report | Supplier PO Amendment | Supplier Schedule Report | Suppiler Schedule Amendment | Subcontractor PO Report | Subcontractor PO Amendment | SC Schedule Report | SubContract Sch Amendment" +
                    " | " + "Service PO Report | Cash Expenses Report | SupplierScheduleAmd | Service Purchase Order Amendment GST | ServicePoAmd | Purchase Bill Voucher | Purchase Order Details | PO Summary" +
                    " | " + "MRP | MRP Reports | Minimum Maximum Stock | Minimum Maximum Stock Report | Product Type Summary | Product Type Report | Indent Vs Purchase Order | IndentVsPORpt" +
                    " | " + "Components VS Supplier | Schedule Summary | Schedule Summary Report | PO Vs GRN | Supplier PO Pending | Purchase Indent Vs Purchase order | Purchase Indent Vs PO Report | Custom Build Report" +
                    " | " + "Purchase Pending | Budget | Budget Report";
                case "Production": return "Tool History Card | Tool History Card Report | Product Cost | Machine Vs Summary | Machine Vs Summary - ESCON | OEE Report | OEE ReportNew | OEE" +
                    " | " + "OEEReportRam | Plan Vs Actual | Plan Vs Actual Report | Operation | Operations | Flow   Process | Flow Process | BOM" +
                    " | " + "BOM   Approval | BOM Approval | Machine Category | Machine or Line | Machine Details | Mould | Mould Details | Sticker Configuration" +
                    " | " + "Flow Process Approval | Process Approval | Tool | Tool Master | Tool Family | Shearing Layout | Shearing Layout Approval | Part Vs Machine Mapping" +
                    " | " + "Product Type Wise Flow Process | Product Type Wise FlowProcess | Shift | Shift Master | Machine Mapping | Operation Order | Batch Creation Flow Process | Unit Vs Part Mapping" +
                    " | " + "UnitVsPartMapping | Production Schedule | Shearing Plan | ShearingPlan | Job Card | Job Initiation | JobCard Transfer | JobCard Close" +
                    " | " + "Kanban Close | Batch Creation | Material Request | General Material Request | General Request | RM Conversion Request | Shearing Request | Rework Material Request" +
                    " | " + "DisAssemble Material Request | Final Product Request | Final Product Requisition | Batch No Generation | BatchNo Generation | Production Entry | Machine Ideal Hours | Production Deviation Entry" +
                    " | " + "Deviation Entry | NPD Production Entry | Dis Assemble  Entry | Dis Assemble Entry | CNC Production Entry | Machine Hours | Material  Return | Material Return" +
                    " | " + "Return To Store | RM Conversion | Shearing Production Entry | PartConversion | Part Conversion | General Material Return | General Material Return Note | OD Machine" +
                    " | " + "Machine Capacity Planning | Machine Load Analysis | Production Planning | Production Process | Production Process Cost | Powder Coating | Pending Production Entry | Production Master" +
                    " | " + "Production Master Report | BOM Details | FG Coverage | BOM Reports | Production Summary | JobCard | JobCard Details | General Request Report" +
                    " | " + "ReturnTo Store | ReturnToStore Report | Material Request Report | Jobcard Operation Wise Drawing | Jobcard-OperationWiseDrawingDetails | Jobcard Trace | Production Summary Detailed | Production Schedule  Summary" +
                    " | " + "Production Schedule Summary | Production Card Report | SerialNo Allocation | Shearing Production Entry Summary | Zig Zag Production Entry | ZigZagProduction Summary Report | JobCard Status | JobCard Status Report" +
                    " | " + "Operator Wise Production | Operator Wise Production Report | Production Revision | Production Revision  Report | Traceability | JobCard vs Grn Report | Material Request Vs Issue | Item Prodution Summary" +
                    " | " + "Item Production Summary | Part Conversion Summary | Part Conversion Summary Report | Operation Wise Item Details | Idle Hours Reason | IdleHoursReasonReport | FinalProductRequestionReport | Purchase Order VS GRN Pending Details" +
                    " | " + "JobcardTraceability | Jobcard and Daily Production | Jobcard and Daily Production Report | Customized Report | Production Customized Report | Production Entry Report | Production Dashboard | Operator Wise Dashboard" +
                    " | " + "Machine Wise Production | Job Priority | Production Station Wise Report | Production Process Cost Report";
                case "Quality": return "Defect Analysis | Rejection Analysis | Customer Rejection PPM | Vendor Performance | Subcontractor  Rating Report | Supplier Schedule Vs Grn | Schedule Vs Grn | Leak Test 1" +
                    " | " + "Leak Test 2 | Leakage Test | Dye Penetrant Exam | Bellows Material  Analysis | Bellows Material  Analysis Report | Flange Material Analysis | Flange Material Analysis Report | Final Dimension" +
                    " | " + "SC Dimension | Weld Seam Ray Testing | Weld Seam Ray Testing Report | Dye Penetrant Detection | Dye Penetrant Detection Report | Vendor Rating | Vendor Rating Report | Inhouse PPM" +
                    " | " + "InHouse PPM | Quality Rating For Vendor | Instrument | Jig/Fixture | Gauge | Reason | Reason Master | Item Specification" +
                    " | " + "Lock Release | Rework Item Mapping | Calibration Entry | Customer Inspection | Receiving Inspection(Customer) | Supplier Inspection | Receiving Inspection | Subcontractor Inspection" +
                    " | " + "Final Inspection | InProcess Inspection | Material Return Inspection | Sales Return Inspection | Material Return Inspection 1 | Sales Return Inspection 1 | Scrap Approval | Flash" +
                    " | " + "Flash Report | Internal Inspection | Flash Report Subcontractor | S Flash Report SC | Stock Inward Transfer Inspection | ST Inward Inspection | Pre-Insp | Pre Dispatch Inspection" +
                    " | " + "Customer Complaint Register | FrmCustomerComplaint | Customer Complaint Approval | FrmCustomerComplaintApproval | CustCompRep | Quality Master | Quality Master Report | Supplier Rejected Quantity" +
                    " | " + "FM.QA.40-(Supplier) | Subcontractor Rejected Quantity | FM.QA.40-(Subcontractor) | Final Inspection Report | Inprocess Inspection | Inprocess Inspection Report | Pre delivery Inspection | Pre delivery Inspection Report" +
                    " | " + "Inspection Pending | Inspection Pending Report | Material Return Inspection Report | Subcontractor Inspection Report | Customer Inspection Report | FlashNewRpt | CaliEntryRpt | Inspection Summary" +
                    " | " + "Summary Report | Inspection Summary(Line Return) | Calibration | Calibration Report | Inspection PPM | PPM | Scrap | Scrap Reports" +
                    " | " + "Quality Rating | PDI | PDI Report | Inspection Rejection And Rework | Rejection And Rework Summary | Custom Built Report | Quality Customized Report | Bellows" +
                    " | " + "Bellows Report";
                case "R&D": return "Item Specification | Flow Process | Operation Master | BOM | Mould Master | Flow Process Approval | Purchase Indent Note | Supplier Enquiry" +
                    " | " + "Supplier Quotation | Purchase Order | Purchase Order Amendment | Purchase Order Schedule | Purchase Order Amendment Schedule | Supplier GRN | Supplier Inspection | Job Order" +
                    " | " + "Job Card | Job Initiation Note | Purchase Indent Note Report | Purchase Order Report";
                case "Stores": return "BankStatement -- Uma | Bank Stock Statement | BankStatement -- Cppl | Bank Stock Statement Cppl | Bank Statement -- SivaSakthi | BankStatementSivaSakthi | Bank statement -- Rams | Bank statement Rams" +
                    " | " + "Stock Value Report | Dc In Vs Out Report | Work In Process Stock | RM Stock | Item Wise Opening Stock | Item Wise Opening | JobCard Wise Opeing Stock | JobCard Wise Opening" +
                    " | " + "Item Stock Reconcilation | Final Stock Reconcilation | Part Stock Reconcilation | SubContractor Stock Reconcilation | SubContractor Reconcilation | SubContractor Wise Opening Stock | SubContractor Wise Opening | Issue Stock Reconcilation" +
                    " | " + "Customer Stock Reconcilation | Customer Wise Opening Stock | Customer  Stock Opening | Scrap Stock Reconcilation | Scrap Reconcilation | Gate Inward | Gate Outward | Pending Customer Dc No" +
                    " | " + "Pending Customer DcNo | Direct Gate Inward | DirectGateInward | Subcontractor DC | Returnable / Non Returnable DC | Returnable Dc | Subcontractor Dc(without Jobcard) | Customer GRN" +
                    " | " + "Supplier GRN | Subcontractor GRN | Returnable GRN | Production GRN | Material Discrepancy Advice | Sc GRN (without jobcard) | Stock Transfer Inward | Stock Transfer In" +
                    " | " + "Stores Inward | Stock Journal | Stock Outward | Stock Transfer Outward Note | Stock Inward | Stock Transfer Inward Note | Work Center Stock Transfer | Stock Transfer WorkCenter" +
                    " | " + "In Out Stock Details | InOutStockMovement | Stock Statement | Production Request | Rework Material Issue | Material Issue | General material Issue | General Issue" +
                    " | " + "DisAssemble Issue | Nesting Transaction | Final Product Issue | Gate Inward Supplier | GateInward Report | Subcontractor DC Report | Returnable DC | Returnable DC Report" +
                    " | " + "Supplier GRN Report | Subcontractor GRN Report | Customer GRN Report | Returnable GRN Report | Production Request Report | Production GRN Report | Stock Inward Details | General Material Issue" +
                    " | " + "SubContractor Stock | SubCon Stock Report | Issue Stock | MDA Report | Issue Slip | Supplier GRN Summary Crystal | Supplier Grn | Supplier GRN Summary Screen" +
                    " | " + "Subcontractor DC Summary | Subcontractor GRN Summary | Customer GRN Summary | Stock Summary | Stock Valuation | Stock Value Summary | Gate Inward Summary | Gate Outward Summary" +
                    " | " + "Stock Valuation Weight | Subcontractor DC Vs GRN | Returable / Non Returable DC | Returnable Non Returnable Summary | Returnable DC Vs Returnable GRN | Returnable DCVsGRN Report | Customer GRN VS DC | Customer GRN VS DC Summary Report" +
                    " | " + "PO Vs GRN | Material Request Vs Issue | Item Req Vs Issue | General Material Request | General Material Request Vs Issue | Purchase Order VS GRN Ageing | PoVsGrnAgeingReport | Supplier Schedule Vs GRN" +
                    " | " + "Subcontractor Schedule Vs DC | Vendor Schedule | VendorScheduleSummary | Inventory | Inventory Report | Final Product Issue Report | Gate Inward Status | GateInwardStatusRpt" +
                    " | " + "SubContractor Schedule Vs Grn | SubContractor Vs Grn Details | Gate Inward Pending | Supplier Grn Pending | Supplier GRN Pending | SubContractor Grn Pending | Subcontractor GRN Pending | SubContractor DC Pending" +
                    " | " + "Gate Outward Pending | GateOutward Pending | Stock Details | Item Stock Tracking | Overall Item Transaction | In Out Stock Movement | In Out Stock Movement Report | JobCard Wise Stock" +
                    " | " + "JobCardWiseStock | Stock Transfer Inward Vs Outward | STInOut | Grn Wise Stock | GrnWiseStock | Opening Stock | Opening Stock Report | Operation Wise Stock" +
                    " | " + "Operation Wise Stock Report | Item Vs Stage Wise | ItemStockVsStagewiseReport | Overall Transaction Item Wise Tracking | OverallTransactionItemwiseTracking | Item Ledger | WIP  Ledger | WIP Ledger" +
                    " | " + "SFG Ledger | FG SFG Ledger | SubContractor Ledger | FG Ledger | Customer Ledger | Scrap Ledger | Customer Grn Vs Dc Ledger | Customer Grn Vs Dc" +
                    " | " + "Customized Report | Stores Customized Report | Stores Pending | Sc Returnable Copy | ScReturnableCopyReport | Material Consuption | Production Label Rpt | Supplier Label Rpt";
                case "Task": return "Task Entry";
                case "Project": return "Tool | Tool Master | Tool Family | Break Down Requisition | Break Down Tool | BOM Template | Item Master Template | Item Mater Drawing Upload" +
                    " | " + "Item Mater Drawing Upload PT | Generate BOM | Item Drawing Approval | Internal Work Order | Tool Internal WoNo | BOM | Tool Bom | Flow Process" +
                    " | " + "Tool Flow Process | Material Request | Tool Material Request | Material Issue | Tool Material Issue | Production Entry | Tool Production Entry | Material Cost" +
                    " | " + "Machine Cost | PO Alternate Mapping | Tool History Card | Tool History Card Report | Production Summary | Tool Production Summary | Tool Flow Process Report | Item Vs Stage Wise" +
                    " | " + "Item Vs Stagewise Report | Material Cut List | Manfacturing Process | Manfacturing Process Report | Item Drawing | Item Drawing Report | Project Kick Off | ItemMaster Template Report" +
                    " | " + "PTR | PTR Report | Bom | Tool Bom Report";
                case "Personal profile": return "Leave Request | User Leave Request | Loan Request | User Loan Request | Permission Request | User Permission Request | OD Request | User OD Request" +
                    " | " + "Resignation Form | User Resignation Form | Reset Password | User ResetPassword | Pay Slip | User Pay Slip | Attendance Register | User Attendance Register" +
                    " | " + "Request Status | User Request Status | Leave Request Report";
                default: return "";
            }
        }
    }
}
