using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmProductionEntryNew : Form
    {
        // SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, ShortName, TmpInc;
        int _intIncNo;

        DataTable dt = new DataTable();
        int i = 1;
        int Count = 0;

        SqlConnection con;
        SqlCommand cmd;

        public FrmProductionEntryNew()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntHd", "IncNo", "LocationCode", TxtLocCode.Text, "AccYear", TxtAccYear.Text);
                    TxtProdno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtProdDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtProdDt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtProdDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                    CmbProdType.Enabled = true;

                    

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        protected void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntHd", "IncNo", "LocationCode", TxtLocCode.Text, "AccYear", TxtAccYear.Text);
                    TxtProdno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    CmbProdType.Enabled = true;



                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //**//  
                case "Location":
                    SW.SWComSearch("PrdEntryCallsearch", "Location", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "OperationNew":
                    if (Cmbjobcardtype.Text == "General")
                    {
                        SW.SWComSearch("PrdEntryCallsearch", "OperationNew", "OperationNew", TxtItemCode.Text, TxtMacCode.Text, TxtBinNo.Text, TxtJobCardNo.Text, TxtLocCode.Text, "", "", "", "");
                    }
                    else
                    {
                        SW.SWComSearch("PrdEntryCallsearch", "FlowOperation", "OperationNew", TxtItemCode.Text, Cmbjobcardtype.Text, TxtBinNo.Text, TxtJobCardNo.Text, TxtLocCode.Text, "", "", "", "");
                    }
                    break;       

                case "Employee":
                    SW.SWComSearch("PrdEntryCallsearch", "FlowItem", "Employee","", "", "", "", "", "", "", "", "");
                    break;

                case "MachineNo":
                    SW.SWComSearch("PrdEntryCallsearch", "MachineNo", "MachineNo", "", "", "", "", "", "", "", "", "");
                    break;
                case "Operator":
                    SW.SWComSearch("PrdEntryCallsearch", "Operator", "Operator", "", "", "", "", "", "", "", "", "");
                    break;
                case "Filter1":
                    SW.SWComSearch("PrdEntryCallsearch", "Filter1", "Filter1", TxtSBinNo.Text, TxtSItemCode.Text, TxtSJobCardNo.Text, TxtSReItemCode.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter2":
                    SW.SWComSearch("PrdEntryCallsearch", "Filter2", "Filter2", TxtSBinNo.Text, TxtSItemCode.Text, TxtSProdNo.Text, TxtSReItemCode.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter3":
                    SW.SWComSearch("PrdEntryCallsearch", "Filter3", "Filter3", TxtSJobCardNo.Text, TxtSItemCode.Text, TxtSProdNo.Text, TxtSReItemCode.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter4":
                    SW.SWComSearch("PrdEntryCallsearch", "Filter4", "Filter4", TxtSJobCardNo.Text, TxtSItemCode.Text, TxtSProdNo.Text, TxtSBinNo.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                case "Filter5":
                    SW.SWComSearch("PrdEntryCallsearch", "Filter5", "Filter5", TxtSJobCardNo.Text, TxtSReItemCode.Text, TxtSProdNo.Text, TxtSBinNo.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SLocation":
                    TxtSLocationCode.Text = FrmViewNew.listvar;
                    break;
                case "Location":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                  
                    break;

                case "MachineNo":
                    TxtMachineCode.Text = FrmViewNew.listvar;
                    TxtMachineName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Operator":
                    TxtOperationCode.Text = FrmViewNew.listvar;
                    TxtOperationName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Machine":
                    TxtMacCode.Text = FrmViewNew.listvar;
                    TxtMacName.Text = FrmViewNew.ListSubVar;
                    
                    Callsearch("BinNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV.ShowDialog(this);
                    
                    ShitDetails();



                 
                    break;
                case "BinNo":
                    TxtBinNo.Text = FrmViewNew.listvar;
                    TxtItemCode.Text = FrmViewNew.ListSubVar;
                    TxtItemName.Text = FrmViewNew.ListSubVar1;
                    TxtJobCardNo.Text = FrmViewNew.ListSubVar2;
                    TxtCustPartNo.Text = FrmViewNew.ListSubVar3;
                    TxtStkQty.Text = "0";
                   
                    Callsearch("OperationNew");
                    SWOT_MFG.FrmViewNew FrmV2 = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV2.ShowDialog(this);


                    break;


                case "OperationNew":
                   
                    TxtRetItemCode.Text = "";
                    TxtRetItemName.Text = "";
                    TxtOperatorCode.Text = "";
                    TxtOperatorName.Text = "";
                    TxtStkQty.Text = "0";
                    
                    
                    TxtOperatorCode.Text = FrmViewNew.listvar;
                    TxtOperatorName.Text = FrmViewNew.ListSubVar;
                    TxtRetItemCode.Text = FrmViewNew.ListSubVar1;
                    TxtRetItemName.Text = FrmViewNew.ListSubVar2;
                    TxtPartType.Text = FrmViewNew.ListSubVar3;

                    //string DuyalFlag = "";
                    //string CurrentCategory = "";
                    //DataTable dt = new DataTable();



                    //if (Cmbjobcardtype.Text == "General")
                    //{
                    //    dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtItemCode.Text, TxtBinNo.Text, TxtRetItemCode.Text, TxtOperatorCode.Text, "", "DuyalOpStatus");
                    //    if (dt.Rows.Count > 0)
                    //    {
                    //        if (Convert.ToString(dt.Rows[0]["RetStatus"]).ToUpper() != "OK")
                    //        {
                    //            MessageBox.Show(dt.Rows[0]["RetStatus"].ToString(), SW.strCompanyName);
                    //            TxtRetItemCode.Text = "";
                    //            TxtRetItemName.Text = "";
                    //            TxtOperatorCode.Text = "";
                    //            TxtOperatorName.Text = "";
                    //            TxtStkQty.Text = "0";
                    //            return;
                    //        }

                    //    }
                    //    else
                    //    {
                    //        return;
                    //    }



                    //    Count = 0;
                    //    string RCode = "", AltOpCode = "";
                    //    int opno = 0;
                    //    DuyalFlag = SW.SWGet_Name("DuyalOperation", "Tbl_Itemhd", "ItemCode", TxtItemCode.Text);
                    //    CurrentCategory = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", "");

                    //    opno = Convert.ToInt16(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", ""));
                    //    int PrevOPNo = opno - 10;
                    //Repeat:
                    //    RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                    //    string OpType = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", "");
                    //    AltOpCode = Convert.ToString(SW.SWGetTblFld("AltOpCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));


                    //    if (OpType == "Secondary")
                    //    {
                    //        PrevOPNo = PrevOPNo - 10;
                    //        goto Repeat;
                    //    }

                    //    if ( CurrentCategory == "Alternate")
                    //    {
                    //        PrevOPNo = PrevOPNo - 10;
                    //        goto Repeat;
                    //    }

                    //    if (OpType == "Alternate")
                    //    {
                    //        string BinExists = SW.SWGet_NameTwo("BarCode", "ViwDuyalBins", "BarCode", TxtBinNo.Text, "RetItemCode", RCode.ToString());
                    //        if (BinExists == "")
                    //        {
                    //            PrevOPNo = PrevOPNo - 10;
                    //        }

                    //        RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                    //    }

                    //    dt.Rows.Clear();
                    //    dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", "SBinStock");
                    //    if (dt.Rows.Count > 0)
                    //    {
                    //        TxtStkQty.Text = dt.Rows[0]["Quantity"].ToString();

                    //    }
                    //    else
                    //    {
                    //        TxtStkQty.Text = "0";
                    //    }

                    //}
                    //else if (Cmbjobcardtype.Text == "Rework")
                    //{

                    //    string RCode = "";
                    //    int opno = 0;

                    //    opno = Convert.ToInt16(SW.SWGetTblFld("OpNo", "ViwRWJCProcess", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "RWJcNo",TxtJobCardNo.Text));
                    //    string StockFlag = "";
                    //    if (opno == 10)
                    //    {
                    //        StockFlag = "ReworkStockType";
                    //        RCode = TxtItemCode.Text;

                    //    }
                    //    else
                    //    {
                    //        StockFlag = "PartStockType";
                    //        int PrevOPNo = opno - 10;
                    //        RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "ViwRWJCProcess", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "RWJcNo", TxtJobCardNo.Text));
                    //    }

                    //    dt.Rows.Clear();
                    //    dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", StockFlag);
                    //    if (dt.Rows.Count > 0)
                    //    {
                    //        TxtStkQty.Text = dt.Rows[0]["Quantity"].ToString();

                    //    }
                    //    else
                    //    {
                    //        TxtStkQty.Text = "0";
                    //    }
                    
                    //}


                    
                    TxtPrdQty.Clear();
                    TxtAccQty.Clear();
                    TxtRejQty.Clear();
                    TxtPrdQty.Focus();
                  
                    break;
                case "Employee":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    TxtCustPartNo.Text = FrmViewNew.ListSubVar1;
                    break;
                case "Filter1":
                    TxtSProdNo.Text = FrmViewNew.listvar;
                    break;
                case "Filter2":
                    TxtSJobCardNo.Text = FrmViewNew.listvar;
                    break;
                case "Filter3":
                    TxtSBinNo.Text = FrmViewNew.listvar;
                    break;
                case "Filter4":
                    TxtSReItemCode.Text = FrmViewNew.listvar;
                    break;
                case "Filter5":
                    TxtSItemCode.Text = FrmViewNew.listvar;
                    TxtSItemName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertLocation(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertLocation(StrFlagtype);
            }
        }

        private void InsertLocation(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            dt.Rows.Clear();

            string com = TxtLocCode.Text + TxtProdno.Text + "/" + TxtAccYear.Text;

            dt = BL.PrdEntryNew(com.ToString(), TxtProdDt.Text, _intIncNo.ToString(), TxtAccYear.Text, CmbShift.Text, TxtRemark.Text,
             SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,
             TxtLocCode.Text, CmbProdType.Text, Cmbjobcardtype.Text, TxtMachineCode.Text, TxtMachineName.Text, TxtStartTime.Text, TxtEndTime.Text, TxtBinNo.Text, TxtItemCode.Text, TxtItemName.Text, TxtPartType.Text, TxtRetItemCode.Text, TxtRetItemName.Text, TxtJobCardNo.Text,
             TxtStkQty.Text, TxtPrdQty.Text, TxtAccQty.Text, TxtRwQty.Text, TxtRejQty.Text, TxtEmployeeCode.Text, TxtOperatorCode.Text,txtEmployeeName.Text,txtRejectionReason.Text,TxtOperationCode.Text,TxtOperationName.Text);

            //StrErrorResult = SW.CheckErrorinDatatable(dt);
            StrErrorResult = SW.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                TxtLocCode.Clear();
                TxtLocName.Clear();
                TxtMacCode.Clear();
                TxtMacName.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtCustPartNo.Clear();
                TxtBinNo.Clear();
                TxtJobCardNo.Clear();
                TxtStartTime.Clear();
                TxtEndTime.Clear();
                TxtStkQty.Clear();
                TxtPrdQty.Clear();
                TxtAccQty.Clear();
                TxtRejQty.Clear();
                TxtRwQty.Clear();
                TxtRetItemCode.Clear();
                TxtRetItemName.Clear();
                TxtPartType.Clear();
                TxtEmployeeCode.Clear();
                txtEmployeeName.Clear();
                TxtRemark.Clear();
                TxtProdno.Clear();
                TxtAccYear.Clear();
                TxtProdDt.Clear();
                TxtOperatorCode.Clear();
                TxtOperatorName.Clear();
                txtBinHistory.Clear();
                TxtMachineCode.Clear();
                TxtMachineName.Clear();
                TxtOperationCode.Clear();
                TxtOperationName.Clear();
                CmbShift.SelectedIndex = -1;
                CmbProdType.SelectedIndex = -1;
                Cmbjobcardtype.SelectedIndex = -1;
                Cmbjobcardtype.SelectedIndex = -1;
                SW.SetFunctionalrights("Production", "CNC Production Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                /// FillGrid();
                CmbProdType.Text = "FG";
                //CmbShift.Text = "General";
              //  Cmbjobcardtype.Text = "General";
                txtEmployeeName.Text = MdlAuto.StrUserName;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                Count = 0;
                // AutoCostCenterCode();
                CodeGen();
                Cmbjobcardtype.SelectedIndex = -1;
                TxtMacName.Focus();

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocCode.Focus();
                    return;
                }

                if (Cmbjobcardtype.Text == "")
                {
                    MessageBox.Show("Jobcard Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocCode.Focus();
                    return;
                }

                //if (txtRejectionReason.Text == "" && Convert.ToDouble(TxtRejQty.Text) > 0)
                //{
                //    MessageBox.Show("Rejection Reason Should Be Must", SW.strCompanyName);
                //    txtRejectionReason.Focus();
                //    return;
                //}

                //if (TxtMacName.Text == "")
                //{
                //    MessageBox.Show("Machine No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtMacName.Focus();
                //    return;
                //}
                //if (TxtBinNo.Text == "")
                //{
                //    MessageBox.Show("Bin No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtBinNo.Focus();
                //    return;
                //}

                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Item Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtItemCode.Focus();
                    return;
                }


                if (TxtRetItemCode.Text == "")
                {
                    MessageBox.Show("ReturnItem Code not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtRetItemCode.Focus();
                    return;
                }
                 if (TxtOperatorName.Text == "")
                {
                    MessageBox.Show("Operation Name should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtOperatorName.Focus();
                    return;
                }
                //if (TxtJobCardNo.Text == "")
                //{
                //    MessageBox.Show("JobCard No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtJobCardNo.Focus();
                //    return;
                //}
               

                if (TxtPrdQty.Text == "" || TxtPrdQty.Text == "0")
                {
                    MessageBox.Show("Production Qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPrdQty.Focus();
                    return;
                }                             
                                
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        Count = 0;
                        FillJobGridNEw();
                        if (Count == 1)
                        {
                            return;
                        }

                        if (Convert.ToDouble(TxtPrdQty.Text) > Convert.ToDouble(TxtStkQty.Text))
                        {
                            MessageBox.Show("Available Stock Is :" + (TxtStkQty.Text).ToString(), SW.strCompanyName);
                            TxtPrdQty.Text = "0";
                            return;
                        }

                        if (TxtPrdQty.Text == "" || TxtPrdQty.Text == "0")
                        {
                            TxtPrdQty.Focus();
                            return;
                        }  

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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                    SW.SetFunctionalrights("Production", "CNC Production Entry");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    TxtLocCode.Clear();
                    TxtLocName.Clear();
                    TxtMacCode.Clear();
                    TxtMacName.Clear();
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                    TxtCustPartNo.Clear();
                    TxtBinNo.Clear();
                    TxtJobCardNo.Clear();
                    TxtStartTime.Clear();
                    TxtEndTime.Clear();
                    TxtStkQty.Clear();
                    TxtPrdQty.Clear();
                    TxtAccQty.Clear();
                    TxtRejQty.Clear();
                    TxtRwQty.Clear();
                    TxtRetItemCode.Clear();
                    TxtRetItemName.Clear();
                    TxtPartType.Clear();
                    TxtEmployeeCode.Clear();
                    txtEmployeeName.Clear();
                    TxtRemark.Clear();
                    TxtProdno.Clear();
                    TxtAccYear.Clear();
                    TxtProdDt.Clear();
                    txtBinHistory.Clear();
                    TxtMachineCode.Clear();
                    TxtMachineName.Clear();
                    TxtOperationCode.Clear();
                    TxtOperationName.Clear();
                    StrAction = "Save";                  
                    txtEmployeeName.Text = MdlAuto.StrUserName;
                    TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                    TxtLocName.Focus();
                    CmbProdType.Text = "FG";
                    //CmbShift.Text = "General";
                    //Cmbjobcardtype.Text = "General";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    Count = 0;
                    CodeGen();
                    TxtOperatorCode.Clear();
                    TxtOperatorName.Clear();
                    Cmbjobcardtype.SelectedIndex = -1;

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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocationCode.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectProdEntryNew("", "", "", "", "", "", "FillGrid","");
            if (selectDtData.Rows.Count > 0)
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = selectDtData;
                SW.SWRowHeaderNo(GrdType);
            }
            else
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = selectDtData;
                GrdType.Refresh();
            }
               /* for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["ProductionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["PartNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = selectDtData.Rows[i]["PartName"].ToString();
                    GrdType.Rows[i].Cells[5].Value = selectDtData.Rows[i]["OperationName"].ToString();
                    GrdType.Rows[i].Cells[6].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                }*/
            
            

        }

        private void FillProcessDEtails()
        {
            //GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectProdEntryNew(TxtSProdNo.Text, TxtJobCardNo.Text, TxtSBinNo.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "Process","");



            if (selectDtData.Rows.Count > 0)
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = selectDtData;
                SW.SWRowHeaderNo(GrdType);
            }
            else
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = selectDtData;
                GrdType.Refresh();
            }



           /* if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["ProductionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["PartNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = selectDtData.Rows[i]["PartName"].ToString();
                    GrdType.Rows[i].Cells[5].Value = selectDtData.Rows[i]["OperationName"].ToString();
                    GrdType.Rows[i].Cells[6].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdType);*/
        }



        private void FillShowAll()
        {
            //GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectProdEntryNew(TxtSProdNo.Text, TxtJobCardNo.Text, TxtSBinNo.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "ShowAll","");


            if (selectDtData.Rows.Count > 0)
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = selectDtData;
                SW.SWRowHeaderNo(GrdType);
            }
            else
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = selectDtData;
                GrdType.Refresh();
            }


           /* if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["ProductionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["PartNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = selectDtData.Rows[i]["PartName"].ToString();
                    GrdType.Rows[i].Cells[5].Value = selectDtData.Rows[i]["OperationName"].ToString();
                    GrdType.Rows[i].Cells[6].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdType);*/
        }


        private void FrmLocation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLocation_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("Production", "CNC Production Entry");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLocation_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLocation_Load(object sender, EventArgs e)
        {
            try
            {

                SW.SetFunctionalrights("Production", "CNC Production Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                CmbProdType.Text = "FG";
                //CmbShift.Text = "General";
               // Cmbjobcardtype.Text = "General";
                CmbProdType.Enabled = false;
                TxtLocCode.Focus();
                txtEmployeeName.Text = MdlAuto.StrUserName;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
               
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                TxtMacName.Focus();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Digit()
        {
            if (TxtStkQty.Text == "") TxtStkQty.Text = "0";
            if (TxtPrdQty.Text == "") TxtPrdQty.Text = "0";
            if (TxtAccQty.Text == "") TxtAccQty.Text = "0";
            if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
                      
        }
        public void DisplayHeaderTable(String ProductionNo, String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectProdEntryNew(ProductionNo, "", "", "", "", "", "SelectHd","");
                if (dt.Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= dt.Rows.Count - 1)
                    {
                        if (Convert.ToString(dt.Rows[i]["ProductionDate"]) == "")
                        {
                            TxtProdDt.Text = "";
                        }
                        else
                        {
                            TxtProdDt.Text = (Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy"));
                        }
                        CmbShift.Text = dt.Rows[i]["Shift"].ToString();
                        TxtRemark.Text = dt.Rows[i]["Remarks"].ToString();
                        CmbProdType.Text = dt.Rows[i]["ProductType"].ToString();
                        Cmbjobcardtype.Text = dt.Rows[i]["JobcardType"].ToString();
                        TxtMachineCode.Text = dt.Rows[i]["MachineCode"].ToString();
                        TxtMachineName.Text = dt.Rows[i]["MachineName"].ToString();
                        TxtOperationCode.Text = dt.Rows[i]["OperatorCode1"].ToString();
                        TxtOperationName.Text = dt.Rows[i]["OperatorName1"].ToString();

                        if (dt.Rows[0]["StartTime"].ToString() !=""  && dt.Rows[0]["EndTime"].ToString() !="")
                        {
                            TxtStartTime.Text = Convert.ToDateTime(dt.Rows[0]["StartTime"]).ToString("HH:mm");
                            TxtEndTime.Text = Convert.ToDateTime(dt.Rows[0]["EndTime"]).ToString("HH:mm");
                        }
                        TxtItemCode.Text = dt.Rows[i]["PartNo"].ToString();
                        TxtItemName.Text = dt.Rows[i]["PartName"].ToString();
                        TxtCustPartNo.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                        TxtPartType.Text = dt.Rows[i]["PartType"].ToString();
                        TxtRetItemCode.Text = dt.Rows[i]["RetItemCode"].ToString();
                        TxtRetItemName.Text = dt.Rows[i]["RetItemName"].ToString();
                        TxtJobCardNo.Text = dt.Rows[i]["JobCardNo"].ToString();
                        TxtStkQty.Text = dt.Rows[i]["StockQty"].ToString();
                        TxtPrdQty.Text = dt.Rows[i]["PrdQty"].ToString();
                        TxtAccQty.Text = dt.Rows[i]["AcceptQty"].ToString();
                        TxtRwQty.Text = dt.Rows[i]["ReworkQty"].ToString();
                        TxtRejQty.Text = dt.Rows[i]["RejectQty"].ToString();
                        TxtOperatorCode.Text = dt.Rows[i]["OPCode"].ToString();
                        TxtOperatorName.Text = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", dt.Rows[i]["OPCode"].ToString());
                        //TxtEmployeeCode.Text = dt.Rows[i]["EmployeeCode"].ToString();
                        //txtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        //if (txtEmployeeName.Text == "")
                        //{
                        //    txtEmployeeName.Text = SW.SWGet_Name("UserName", "Tbl_Logindetails", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        //}
                        txtRejectionReason.Text = SW.SWGet_Name("Remarks", "Tbl_PrdEntJob", "ProductionNo", ProductionNo);
                        

                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 7)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        SW.SWFormButtonStatus(this, StrAction);
                        TxtLocCode.Text = GrdType.CurrentRow.Cells[6].Value.ToString();
                        TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtProdno.Text = sps[0].Substring(Convert.ToInt32(TxtLocCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        tabControl1.SelectedTab = Add;
                        CmbShift.Focus();
                        CmbProdType.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        //FrmLocation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectProdEntryNew(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "", "", "", "Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                CodeGen();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            FillGrid();
                        }
                        //}
                        // }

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

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtStateName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void txtStateName_Enter(object sender, EventArgs e)
        {


        }

        private void txtStateName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtStateName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtStateName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtMacName.Focus();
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

        private void TxtLocationCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtLocName, LblF1, 0);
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

        private void TxtLocationCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtMacName.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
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

        private void TxtLocationCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtMacName.Focus();
                    }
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

        private void TxtLocationCategory_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationCategory_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {

        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocationCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    GrdType.Rows.Clear();
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.SelectLocation(TxtSLocationCode.Text, "Select");
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                            GrdType.Rows[i].Cells[1].Value = selectDtData.Rows[i]["LocationName"].ToString();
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

        private void TxtShortName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtShortName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtShortName_Validated(object sender, EventArgs e)
        {

        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        CodeGen();
                        txtEmployeeName.Text = MdlAuto.StrUserName;
                        TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                        }
                        CmbProdType.Text = "FG";
                        //CmbShift.Text = "General";
                       // Cmbjobcardtype.Text = "General";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

                    }
                }
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    CodeGen();
                    txtEmployeeName.Text = MdlAuto.StrUserName;
                    TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    CmbProdType.Text = "FG";
                    //CmbShift.Text = "General";
                    //Cmbjobcardtype.Text = "General";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SetFunctionalrights("Production", "CNC Production Entry");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        CodeGen();
                        txtEmployeeName.Text = MdlAuto.StrUserName;
                        TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                        }
                        CmbProdType.Text = "FG";
                        //CmbShift.Text = "General";
                      //  Cmbjobcardtype.Text = "General";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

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

        private void TxtMail_Validated(object sender, EventArgs e)
        {

        }

        private void TxtOffph_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtPricePanelNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtPricePanelNo_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtPricePanelNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void CmbLocationtype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbGst_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void txtGst_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtStartTime_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }

        private void TxtStartTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtStartTime);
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

        private void TxtEndTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtEndTime);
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

        private void TxtEndTime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtStartTime.Text != "")
                {
                    if (TxtEndTime.Text != "")
                    {
                        if (TxtEndTime.Text.Length == 5)
                        {
                            TimeSpan TS;
                            DateTime DT1 = Convert.ToDateTime(TxtStartTime.Text);
                            DateTime DT2 = Convert.ToDateTime(TxtEndTime.Text);
                            TS = DT2 - DT1;

                        }
                        if (Convert.ToDateTime(TxtEndTime.Text) < Convert.ToDateTime(TxtStartTime.Text))
                        {
                            MessageBox.Show("End Time Should Not Be Lesthen Start Time", CompanyName);
                            TxtEndTime.Clear();
                            TxtEndTime.Focus();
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

        private void TxtMacName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtBinNo.Focus();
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

        private void TxtMacName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Machine");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtBinNo.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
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

        private void TxtMacName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtBinNo.Focus();
                    }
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

        private void TxtBinNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    Callsearch("BinNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtOperatorName.Focus();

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

        private void TxtBinNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                   if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("BinNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtOperatorName.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }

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

        private void TxtOperatorName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("OperationNew");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtPrdQty.Focus();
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

        private void TxtOperatorName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("OperationNew");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtPrdQty.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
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

        private void TxtOperatorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("OperationNew");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtPrdQty.Focus();
                    }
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

        private void txtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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

        private void txtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSProdNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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

        private void TxtSProdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter1");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter1");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter2");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSReItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter4");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSBinNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter3");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter5");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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

        private void TxtSReItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter4");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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

        private void TxtSBinNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter3");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter5");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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

        private void TxtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter2");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter4");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBinNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter3");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Filter5");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdNo_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtSJobCardNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSReItemCode_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSBinNo_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtSItemCode_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSProdNo.Clear();
            TxtSBinNo.Clear();
            TxtSJobCardNo.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtSReItemCode.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            FillShowAll();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtSProdNo.Clear();
            TxtSBinNo.Clear();
            TxtSJobCardNo.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtSReItemCode.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtAccQty.Text), e);          
            
        }

        private void TxtRwQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRwQty.Text), e);
        }

        private void TxtPrdQty_KeyPress(object sender, KeyPressEventArgs e)
       {
            SW.SWNumeric(Convert.ToString(TxtPrdQty.Text), e);
            TxtRejQty.Clear();
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtRejQty.Text), e);
        }

        private void TxtPrdQty_TextChanged(object sender, EventArgs e)
        {
            Digit();
            if (TxtStkQty.Text != "" && TxtPrdQty.Text != "")
            {
                if (Convert.ToDouble(TxtStkQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
                {
                    MessageBox.Show("Stock Qty Should Not Gtreater than Prod Qty");
                    TxtPrdQty.Text = "0";
                    return;
                }
            }
        }

        private void TxtAccQty_TextChanged(object sender, EventArgs e)
        {
            Digit();
            if (TxtPrdQty.Text != "" && TxtAccQty.Text != "")
            {
                if (Convert.ToDouble(TxtPrdQty.Text) < Convert.ToDouble(TxtAccQty.Text))
                {
                    MessageBox.Show("Prod Qty Should Not Gtreater than Acc Qty");
                    TxtAccQty.Text = "0";
                    return;
                }
            }
            //if (TxtAccQty.Text != "")            
            //{

                //if (TxtPrdQty.Text != "")
                //{
                    if (TxtAccQty.Text != "")
                    {
                        if (Convert.ToDouble(TxtPrdQty.Text) >= Convert.ToDouble(TxtAccQty.Text))
                        {
                            string a = Math.Round((Convert.ToDouble(TxtPrdQty.Text) - Convert.ToDouble(TxtAccQty.Text))).ToString();
                            TxtRejQty.Text = a;
                        }

                    }

                //}

           // }

            if (Convert.ToDouble(TxtRejQty.Text) > 0)
            {
                TxtRejQty.BackColor = Color.Red;
            }
            else
            {
                TxtRejQty.BackColor = Color.White;
            }
            
            
        }

        private void TxtRwQty_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAccQty_Validated(object sender, EventArgs e)
        {

            //if (TxtAccQty.Text != "")
            //{


            //    if (TxtPrdQty.Text != "")
            //    {
            //        if (TxtAccQty.Text != "")
            //        {
            //            if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
            //            {
            //                TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtPrdQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
            //                // TxtRwQty.Text = Math.Round((Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRejQty.Text)), 2).ToString();
            //            }

            //        }

            //    }

            //}
         
        }

        private void TxtRejQty_Validated(object sender, EventArgs e)
        {
            //Digit();
            //if (TxtRejQty.Text != "")
            //{

            //    if (TxtPrdQty.Text != "")
            //    {
            //        if (TxtAccQty.Text != "")
            //        {
            //            if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
            //            {

            //                TxtRwQty.Text = Math.Round((Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRejQty.Text)), 2).ToString();
            //            }

            //        }

            //    }
            //}
            //if (Convert.ToDouble(TxtRejQty.Text) > 0)
            //{
            //    TxtRejQty.BackColor = Color.Red;
            //}
        }

        private void TxtRejQty_TextChanged(object sender, EventArgs e)
        {
            //Digit();
            //if (TxtAccQty.Text != "" && TxtRejQty.Text != "")
            //{
            //    if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtRejQty.Text))
            //    {
            //        MessageBox.Show("Acc Qty Should Not Gtreater than Rej Qty");
            //        TxtRejQty.Text = "0";
            //        return;
            //    }
            //}
        }

        private void TxtAccQty_Leave(object sender, EventArgs e)
        {
           
          
        }

        private void TxtRejQty_Leave(object sender, EventArgs e)
        {
        }

        private void TxtEndTime_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEndTime_Leave(object sender, EventArgs e)
        {

        }

        private void RdoScanningProcess_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void TxtBinNo_TextChanged(object sender, EventArgs e)
        {
           

                //if (TxtBinNo.Text.Length > 7)
                //{
                //    if (SW.SWGet_Name("BinNo", "TBl_PartStock", "BinNo", TxtBinNo.Text) != "")
                //    {

                //        DataTable dt = new DataTable();
                //        dt = BL.SelectProdEntryNew(TxtBinNo.Text, "",TxtBinNo.Text, "", "", "", "BinDetails");
                //        if (dt.Rows.Count > 0)
                //        {
                //            TxtJobCardNo.Text = dt.Rows[0]["JobCardNo"].ToString();
                //            TxtItemCode.Text = dt.Rows[0]["MainItem"].ToString();
                //            TxtItemName.Text = dt.Rows[0]["ItemName"].ToString();
                //            TxtCustPartNo.Text = dt.Rows[0]["CustomerPartNo"].ToString();
                //            CmbProdType.Text = dt.Rows[0]["ProductType"].ToString();
                //        }
                //        else
                //        {
                //            MessageBox.Show("This Bin Stock Not Available", SW.strCompanyName);
                //            return;
                //        }

                //    }
                //}

                //if (TxtItemName.Text != "")
                //{
                //    TxtOperatorName.Focus();
            
                //}

        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtProdDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtProdDt);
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

        private void DTP10_Leave(object sender, EventArgs e)
        {

        }

        private void TxtProdDt_Leave(object sender, EventArgs e)
        {
          
        }

        private void DTP10_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtProdDt_Enter(object sender, EventArgs e)
        {
         
        }

        private void DTP10_ValueChanged_1(object sender, EventArgs e)
        {
            TxtProdDt.Text = Convert.ToDateTime(DTP10.Text).ToString("dd/MM/yyyy");
        }

        private void TxtAccQty_KeyDown(object sender, KeyEventArgs e)
        {
            
        }
        private void groupBox5_Leave(object sender, EventArgs e)
        {

        }

        private void TxtRejQty_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(TxtRejQty.Text) > 0)
            {
                TxtRejQty.BackColor = Color.Red;
            }
            else
            {
                TxtRejQty.BackColor = Color.White;
            }
        }


        private void FillJobGrid()
        {
            DataTable DTPart = new DataTable();
            DataTable DtDataStk = new DataTable();
            SqlConnection SqlCon;
            double OPno;
            double ActQty = 0, ExpQty = 0, StockQty = 0, Norms = 0, OldQty = 0, ProdQty = 0;
            double BomRevisionNo = 0;
            Double StkQty = 0.0000, SubStk = 0, SAQty = 0;

            string SubJobCardno, RCode, StrSql;
            int OpNo = 0;

            string DuyalFlag = "";
            string CurrentCategory = "", AltOpCode = "";

            SqlCon = SW.SwotConnection();
            SqlCon.Open();
            StrSql = "";
            SqlDataReader dr;
            //DTPart.Load(dr);
            //dr.Close();
            SqlCon.Close();

            try
            {

                //if (Cmbjobcardtype.Text == "General")
                //{
                String PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", TxtRetItemCode.Text);
                OPno = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", TxtRetItemCode.Text, "", ""));
                String OpCode = SW.SWGetTblFld("OpCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", TxtRetItemCode.Text, "", "");

                if (OPno == 10) /// Live
                {
                   
                        SqlConnection con;
                        DataTable DtDataBom = new DataTable();
                        DataTable DtDataSubBom = new DataTable();

                        if (SW.ChkRepeatDataTwoNew("Tbl_FlowProcessAssem", "ItemCode", TxtItemCode.Text, "OpCode", OpCode) == false)
                        {
                            DtDataBom = BL.PrdEntryBomSelect("SubAssembly", TxtItemCode.Text, OpCode,"");
                        }
                        else
                        {
                            DtDataBom = BL.PrdEntryStkChkNew("BomItem", TxtLocCode.Text, "", "", TxtItemCode.Text, OpCode, "");
                        }

                    


                        Count = 0;
                        SW.SWExecuteQuery("Delete from  Tbl_AssMinQty where SystemIP='" + MdlAuto.SystemIP + "' ");

                        for (int i = 0; i < DtDataBom.Rows.Count; i++)
                        {

                            String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                            String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);

                            string SubStores = SW.SWGet_Name("ChkIsssue", "Tbl_Itemhd", "ItemCode", BMatCode);


                            DtDataStk.Rows.Clear();

                          
                            DtDataStk = BL.PrdEntryStkChkNew("ChkIssueStock",TxtLocCode.Text, "", "", FgCode, BMatCode, "");
                            

                            if (DtDataStk.Rows.Count > 0)
                            {
                                if (DtDataStk.Rows[0]["Qty"] == DBNull.Value || DtDataStk.Rows[0]["Qty"].ToString() == "")
                                {
                                    StkQty = 0;
                                }
                                else
                                {
                                    StkQty = Convert.ToDouble(DtDataStk.Rows[0]["Qty"]);
                                }
                            }


                            DtDataSubBom.Rows.Clear();

                            SAQty = 0; SubStk = 0;
                            DtDataSubBom = BL.PrdEntryStkChk("ChkSA", TxtLocCode.Text, "", "", FgCode, BMatCode, "");
                            if (DtDataSubBom.Rows.Count > 0)
                            {

                                if (SW.ChkRecordsTwo("viwJobcard", "ParentJobCard", "", "SubItemCode", BMatCode) > 0)
                                {
                                    SubJobCardno = SW.SWGet_NameTwo("SubAssJobCardNo", "ViwJobCard", "SubItemCode", BMatCode, "ParentJobCard", "");
                                }
                                else
                                {
                                    SubJobCardno = SW.SWGet_NameTwo("SubAssJobCardNo", "ViwJobCard", "SubItemCode", BMatCode, "JobCardNo", "");
                                }
                                SAQty = Convert.ToDouble(DtDataSubBom.Rows[0]["BOMQty"]);


                                SubStk = 0;
                                DtDataSubBom.Rows.Clear();
                                DtDataSubBom = BL.PrdEntryStkChk("SubStock", TxtLocCode.Text, "", SubJobCardno, FgCode, BMatCode, "");
                                if (DtDataSubBom.Rows.Count > 0)
                                {

                                    if (DtDataSubBom.Rows[0]["Quantity"] == DBNull.Value || DtDataSubBom.Rows[0]["Quantity"].ToString() == "")
                                    {
                                        SubStk = 0;
                                    }
                                    else
                                    {
                                        SubStk = Convert.ToDouble(DtDataSubBom.Rows[0]["Quantity"]);
                                    }
                                }

                                Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomDt", "PartCode", FgCode, "MaterialCode", BMatCode, "", ""));
                               
                                ExpQty = ProdQty * Norms;

                            }
                            else
                            {

                                ProdQty = Convert.ToDouble(TxtPrdQty.Text);
                                Norms = 0;
                                Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomDt", "PartCode", FgCode, "MaterialCode", BMatCode, "", ""));
                                

                                if (Norms == 0)
                                {
                                    MessageBox.Show("This Item :" + BMatCode + " :Check BOM", SW.strCompanyName);
                                    return;
                                }
                                ExpQty = ProdQty * Norms;
                            }

                            con = SW.SwotConnection();
                            con.Open();
                            StrSql = "Select  PrdQty from Tbl_PrdEntJob where JobCardNo='" + "" + "' and PartNo='" + TxtItemCode.Text + "' and ProductionNo='" + TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text + "'";
                            cmd = new SqlCommand(StrSql, con);
                            dr = cmd.ExecuteReader();

                            if (dr.Read())
                            {
                                if (dr["PrdQty"] == DBNull.Value || dr["PrdQty"].ToString() == "")
                                {
                                    OldQty = 0;
                                }
                                else
                                {
                                    OldQty = Convert.ToDouble(dr["PrdQty"].ToString());
                                    OldQty = OldQty * Norms;
                                }
                            }
                            dr.Close();
                            con.Close();

                            ActQty = (StkQty + SubStk) / Norms;
                            SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty,SystemIP)values('" + "" + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(ExpQty, 4) + "," + SW.STRndFormatNo((StkQty + SubStk), 4) + ",'" + MdlAuto.SystemIP + "' )");
                        }


                        if (Count == 1)
                        {
                            GrpPopup.Visible = true;
                            GrpPopup.BringToFront();
                            DataTable DtPopup = new DataTable();
                            DtPopup = BL.PrdEntryStkChk("PopupNew", TxtLocCode.Text, "", "", "", "", "");
                            GridPopup.DataSource = DtPopup;
                            SW.SWRowHeaderNocomp(GridPopup);
                            GridPopup.AutoSizeCols();
                        }

                        con = SW.SwotConnection();
                        con.Open();
                        StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where JobCardNo='" + "" + "' and SystemIP='" + MdlAuto.SystemIP + "' Group by JobCardNo,FgCode ";
                        cmd = new SqlCommand(StrSql, con);
                        dr = cmd.ExecuteReader();

                        if (dr.Read())
                        {
                            if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                            {
                                TxtStkQty.Text = "0";
                            }
                            else
                            {
                                TxtStkQty.Text = Convert.ToDouble(dr["MinQty"].ToString()).ToString();

                            }
                        }
                        dr.Close();
                        con.Close();
                        SW.SWExecuteQuery("Delete from  Tbl_AssMinQty  where  SystemIP='" + MdlAuto.SystemIP + "'");
                    

                }
                else
                {


                    //DuyalFlag = SW.SWGet_Name("DuyalOperation", "Tbl_Itemhd", "ItemCode", TxtItemCode.Text);
                    CurrentCategory = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", "");

                    OpNo = Convert.ToInt16(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", ""));
                    int PrevOPNo = OpNo - 10;
                Repeat:
                    RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                    string OpType = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", "");
                    // AltOpCode = Convert.ToString(SW.SWGetTblFld("AltOpCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));


                    if (OpType == "Secondary")
                    {
                        PrevOPNo = PrevOPNo - 10;
                        goto Repeat;
                    }

                    if (CurrentCategory == "Alternate")
                    {
                        PrevOPNo = PrevOPNo - 10;
                        goto Repeat;
                    }

                    if (OpType == "Alternate")
                    {
                        string BinExists = SW.SWGet_NameTwo("BarCode", "ViwDuyalBins", "BarCode", TxtBinNo.Text, "RetItemCode", RCode.ToString());
                        if (BinExists == "")
                        {
                            PrevOPNo = PrevOPNo - 10;
                        }

                        RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                    }


                    DataTable dt = new DataTable();
                    dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", "SBinStock","");
                    if (dt.Rows.Count > 0)
                    {
                        StockQty = Convert.ToDouble(dt.Rows[0]["Quantity"].ToString());

                    }
                    else
                    {
                        StockQty = 0;
                    }

                    TxtStkQty.Text = StockQty.ToString();

                    if (Convert.ToDouble(TxtPrdQty.Text) > StockQty)
                    {
                        MessageBox.Show("Available Stock Is :" + StockQty.ToString(), SW.strCompanyName);
                        TxtPrdQty.Text = "0";
                        Count = 1;
                        return;

                    }


                    SqlConnection con;
                    DataTable DtDataBom = new DataTable();
                    DataTable DtDataSubBom = new DataTable();

                    if (SW.ChkRepeatDataTwoNew("Tbl_FlowProcessAssem", "ItemCode", TxtItemCode.Text, "OpCode", TxtOperatorCode.Text) == false)
                    {
                        DtDataBom = BL.PrdEntryBomSelect("SubAssembly", TxtItemCode.Text, TxtOperatorCode.Text,"");
                    }

                    for (int i = 0; i < DtDataBom.Rows.Count; i++)
                    {
                        String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                        String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);


                        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomRev", "PartCode", FgCode, "MaterialCode", BMatCode, "", ""));
                        if (Norms == 0)
                        {
                            Norms = 1;
                        }

                        ExpQty = Convert.ToDouble(TxtPrdQty.Text) * Norms;




                        string SubStores = SW.SWGet_Name("ChkIsssue", "Tbl_Itemhd", "ItemCode", BMatCode);


                        string JobCardNo = TxtJobCardNo.Text;
                        con = SW.SwotConnection();
                        con.Open();


                        StrSql = "Select Sum(Quantity) Qty from Tbl_ItemStock where LocationCode='" + TxtLocCode.Text + "'   and ItemCode='" + BMatCode + "'";
                        

                        cmd = new SqlCommand(StrSql, con);
                        dr = cmd.ExecuteReader();
                        StockQty = 0;
                        if (dr.Read())
                        {
                            if (dr["Qty"] == DBNull.Value || dr["Qty"].ToString() == "")
                            {
                                StockQty = 0;
                            }
                            else
                            {
                                StockQty = Convert.ToDouble(dr["Qty"].ToString());
                            }
                        }

                        dr.Close();
                        con.Close();




                        con.Open();
                        StrSql = "Select  PrdQty from Tbl_PrdEntJob where  ProductionNo='" + TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text + "' ";
                        cmd = new SqlCommand(StrSql, con);
                        dr = cmd.ExecuteReader();

                        if (dr.Read())
                        {
                            if (dr["PrdQty"] == DBNull.Value || dr["PrdQty"].ToString() == "")
                            {
                                OldQty = 0;
                            }
                            else
                            {
                                OldQty = Convert.ToDouble(dr["PrdQty"].ToString());
                                OldQty = OldQty * Norms;
                            }
                        }
                        dr.Close();
                        con.Close();

                        ActQty = (StockQty + OldQty) / Norms;
                        SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty,SystemIP)values('" + TxtJobCardNo.Text + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(ExpQty, 4) + "," + SW.STRndFormatNo((StockQty + OldQty), 4) + ",'" + MdlAuto.SystemIP + "' )");
                        if (Count == 0)
                        {

                            if (SW.STRndFormatNo(ExpQty, 4) > SW.STRndFormatNo((Convert.ToDouble(StockQty + OldQty)), 4))
                            {
                                TxtPrdQty.Text = "0";
                                TxtAccQty.Text = "0";
                                Count = 1;

                            }
                            else
                            {

                            }

                        }


                    }

                    if (Count == 1)
                    {
                        groupBox1.Visible = false;
                        GrpPopup.Visible = true;
                        GrpPopup.BringToFront();
                        DataTable DtPopup = new DataTable();
                        DtPopup = BL.PrdEntryStkChk("PopupNew", TxtLocCode.Text, "", "", "", "", "");
                        GridPopup.DataSource = DtPopup;
                        SW.SWRowHeaderNocomp(GridPopup);
                        GridPopup.AutoSizeCols();
                    }

                    con = SW.SwotConnection();
                    con.Open();
                    StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where  SystemIP='" + MdlAuto.SystemIP + "'  Group by JobCardNo,FgCode ";
                    cmd = new SqlCommand(StrSql, con);
                    dr = cmd.ExecuteReader();

                    if (dr.Read())
                    {
                        if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                        {
                            TxtStkQty.Text = "0";
                        }
                        else
                        {
                            /// TxtStkQty.Text = dr["MinQty"].ToString();

                        }
                    }
                    dr.Close();
                    con.Close();

                    SW.SWExecuteQuery("Delete from  Tbl_AssMinQty where SystemIP='" + MdlAuto.SystemIP + "' ");

                    if (Convert.ToDouble(TxtPrdQty.Text) > Convert.ToDouble(TxtStkQty.Text))
                    {
                        //  MessageBox.Show("Available Stock Is :" + TxtStkQty.Text , SW.strCompanyName);
                        TxtPrdQty.Text = "0";
                        return;
                    }
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPopUpClose_Click(object sender, EventArgs e)
        {
            GrpPopup.Visible = false;
            groupBox1.Visible = true;
            groupBox6.Visible = true;
            groupBox1.BringToFront();
            groupBox6.BringToFront();
        }







        private void ShitDetails()
        {

            //////if (new TimeSpan(06, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(14, 00, 0) >= DateTime.Now.TimeOfDay)
            //////{
            //////    CmbShift.Text = "Shift I";
            //////}
            //////else if (new TimeSpan(14, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(22, 00, 0) >= DateTime.Now.TimeOfDay)
            //////{
            //////    CmbShift.Text = "Shift II";
            //////}
            //////else
            //////{
            //////    CmbShift.Text = "Shift III";
            //////}            
        
        }

        private void TxtBinNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtBinNo_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void BtnPRocess_Click(object sender, EventArgs e)
        {
            FillProcessDEtails();
        }

        private void BtnMacScanner_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Machine");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                FrmV.ShowDialog(this);
                 
            }
        }

        private void CmbShift_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnBinWiseStock_Click(object sender, EventArgs e)
        {
          
        }

        private void txtBinHistory_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtProdDt_TextChanged(object sender, EventArgs e)
        {

            if (TxtProdDt.Text.Length == 10)
            {

                if (TxtProdDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Production Date", Convert.ToDateTime(SW.SWDateNow()), Convert.ToDateTime(TxtProdDt.Text), "Current Date") == false)
                    {
                        TxtProdDt.Clear();

                    }
                }

                if (TxtProdDt.Text != "")
                {
                    if (SW.EntryDtChkPrevLess("Production Date", Convert.ToDateTime(SW.SWDateNowPrevious()), Convert.ToDateTime(TxtProdDt.Text), "Current Date") == false)
                    {
                        TxtProdDt.Clear();

                    }
                }
            }

        }

        private void Cmbjobcardtype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void Cmbjobcardtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            //TxtItemCode.Text = "";
            //TxtItemName.Text = "";
            TxtBinNo.Text = "";
            TxtJobCardNo.Text = "";
            TxtOperatorCode.Text = "";
            TxtOperatorName.Text = "";
            TxtPrdQty.Text = "0";
            TxtAccQty.Text = "0";
            TxtOperatorCode.Focus();

        }

        private void lblBranch_Click(object sender, EventArgs e)
        {

        }

        private void TxtMacName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtMacCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtPrdQty.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {

                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtPrdQty.Focus();
                    }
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



        private void FillJobGridNEw()
        {
            DataTable DTPart = new DataTable();
            DataTable DtDataStk = new DataTable();
            SqlConnection SqlCon;
            double OPno;
            double ActQty = 0, ExpQty = 0, StockQty = 0, Norms = 0, OldQty = 0, ProdQty = 0;
            double BomRevisionNo = 0;
            Double StkQty = 0.0000, SubStk = 0, SAQty = 0;

            string SubJobCardno, RCode, StrSql;
            int OpNo = 0;


            string CurrentCategory = "";

            SqlCon = SW.SwotConnection();
            SqlCon.Open();
            StrSql = "";
            SqlDataReader dr;
            //DTPart.Load(dr);
            //dr.Close();
            SqlCon.Close();

            try
            {

                String PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", TxtRetItemCode.Text);
                OPno = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", TxtRetItemCode.Text, "", ""));
                String OpCode = SW.SWGetTblFld("OpCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", TxtRetItemCode.Text, "", "");

                if (OPno == 10) /// Live
                {

                    SqlConnection con;
                    DataTable DtDataBom = new DataTable();
                    DataTable DtDataSubBom = new DataTable();

                    if (SW.ChkRepeatDataTwoNew("Tbl_FlowProcessAssem", "ItemCode", TxtItemCode.Text, "OpCode", OpCode) == false)
                    {
                        DtDataBom = BL.PrdEntryBomSelect("SubAssembly", TxtItemCode.Text, OpCode,"");
                    }
                    else
                    {
                        DtDataBom = BL.PrdEntryStkChkNew("BomItem", "", "", "", TxtItemCode.Text, "", "");
                    }


                    Count = 0;
                    SW.SWExecuteQuery("Delete from  Tbl_AssMinQty where SystemIP='" + MdlAuto.SystemIP + "' ");

                    for (int i = 0; i < DtDataBom.Rows.Count; i++)
                    {

                        String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                        String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);

                        DtDataStk.Rows.Clear();


                        DtDataStk = BL.PrdEntryStkChkNew("ChkIssueStock", TxtLocCode.Text, "", "", FgCode, BMatCode, "");


                        if (DtDataStk.Rows.Count > 0)
                        {
                            if (DtDataStk.Rows[0]["Qty"] == DBNull.Value || DtDataStk.Rows[0]["Qty"].ToString() == "")
                            {
                                StkQty = 0;
                            }
                            else
                            {
                                StkQty = Convert.ToDouble(DtDataStk.Rows[0]["Qty"]);
                            }
                        }

                        DtDataSubBom.Rows.Clear();

           
                        ProdQty = Convert.ToDouble(TxtPrdQty.Text);
                        Norms = 0;
                        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomDt", "PartCode", FgCode, "MaterialCode", BMatCode, "", ""));
                          
                        if (Norms == 0)
                        {
                            MessageBox.Show("This Item :" + BMatCode + " :Check BOM", SW.strCompanyName);
                            return;
                        }

                        ExpQty = ProdQty * Norms;
                        

                        con = SW.SwotConnection();
                        con.Open();
                        StrSql = "Select  PrdQty from Tbl_PrdEntJob where JobCardNo='" + "" + "' and PartNo='" + TxtItemCode.Text + "' and ProductionNo='" + TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text + "'";
                        cmd = new SqlCommand(StrSql, con);
                        dr = cmd.ExecuteReader();

                        if (dr.Read())
                        {
                            if (dr["PrdQty"] == DBNull.Value || dr["PrdQty"].ToString() == "")
                            {
                                OldQty = 0;
                            }
                            else
                            {
                                OldQty = Convert.ToDouble(dr["PrdQty"].ToString());
                                OldQty = OldQty * Norms;
                            }
                        }
                        dr.Close();
                        con.Close();

                        ActQty = (StkQty + OldQty) / Norms;

                        if (Count == 0)
                        {
                            if (SW.STRndFormatNo(ExpQty, 4) > SW.STRndFormatNo((Convert.ToDouble(ActQty)), 4))
                            {
                                TxtPrdQty.Text = "0";
                                TxtAccQty.Text = "0";
                                Count = 1;

                            }
                            else
                            {

                            }

                        }


                        SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty,SystemIP)values('" + "" + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(ExpQty, 4) + "," + SW.STRndFormatNo((StkQty + SubStk), 4) + ",'" + MdlAuto.SystemIP + "' )");
                    }


                    if (Count == 1)
                    {
                        GrpPopup.Visible = true;
                        GrpPopup.BringToFront();
                        DataTable DtPopup = new DataTable();
                        DtPopup = BL.PrdEntryStkChk("PopupNew", TxtLocCode.Text, "", "", "", "", "");
                        GridPopup.DataSource = DtPopup;
                        SW.SWRowHeaderNocomp(GridPopup);
                        GridPopup.AutoSizeCols();
                    }

                    con = SW.SwotConnection();
                    con.Open();
                    StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where JobCardNo='" + "" + "' and SystemIP='" + MdlAuto.SystemIP + "' Group by JobCardNo,FgCode ";
                    cmd = new SqlCommand(StrSql, con);
                    dr = cmd.ExecuteReader();

                    if (dr.Read())
                    {
                        if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                        {
                            TxtStkQty.Text = "0";
                        }
                        else
                        {
                            TxtStkQty.Text = Convert.ToDouble(dr["MinQty"].ToString()).ToString();

                        }
                    }
                    dr.Close();
                    con.Close();
                    SW.SWExecuteQuery("Delete from  Tbl_AssMinQty  where  SystemIP='" + MdlAuto.SystemIP + "'");


                }
                else
                {


                    CurrentCategory = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", "");
                    OpNo = Convert.ToInt16(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "RetItemCode", TxtRetItemCode.Text, "", ""));
                    int PrevOPNo = OpNo - 10;
                Repeat:
                    RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                    string OpType = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", TxtItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", "");

                    if (OpType == "Secondary")
                    {
                        PrevOPNo = PrevOPNo - 10;
                        goto Repeat;
                    }
                    

                    DataTable dt = new DataTable();
                    dt = BL.SelectProdEntryNew(TxtBinNo.Text, TxtJobCardNo.Text, TxtBinNo.Text, RCode.ToString(), "", "", "WIPStock","");
                    if (dt.Rows.Count > 0)
                    {
                        StockQty = Convert.ToDouble(dt.Rows[0]["Quantity"].ToString());

                    }
                    else
                    {
                        StockQty = 0;
                    }


                    OldQty = Convert.ToDouble(SW.SWGetTblFld("PrdQty", "Tbl_PrdEntJob", "ProductionNo", Convert.ToString(TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text), "", "", "", ""));
                  
                    TxtStkQty.Text = (StockQty+OldQty).ToString();

                    if (Convert.ToDouble(TxtPrdQty.Text) > (StockQty + OldQty))
                    {
                        MessageBox.Show("Available Stock Is :" + (StockQty + OldQty).ToString(), SW.strCompanyName);
                        TxtPrdQty.Text = "0";
                        Count = 1;
                        return;

                    }


                  
                    DataTable DtDataBom = new DataTable();
                    DataTable DtDataSubBom = new DataTable();

                    if (SW.ChkRepeatDataTwoNew("Tbl_FlowProcessAssem", "ItemCode", TxtItemCode.Text, "OpCode", TxtOperatorCode.Text) == false)
                    {
                        DtDataBom = BL.PrdEntryBomSelect("SubAssembly", TxtItemCode.Text, TxtOperatorCode.Text,"");
                    }

                    for (int i = 0; i < DtDataBom.Rows.Count; i++)
                    {
                        String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                        String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);


                        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomDt", "PartCode", FgCode, "MaterialCode", BMatCode, "", ""));
                        if (Norms == 0)
                        {
                            Norms = 1;
                        }

                        ExpQty = Convert.ToDouble(TxtPrdQty.Text) * Norms;


                      
                        string JobCardNo = TxtJobCardNo.Text;
                        con = SW.SwotConnection();
                        con.Open();


                        StrSql = "Select Sum(Quantity) Qty from Tbl_ItemStock where LocationCode='" + TxtLocCode.Text + "'   and ItemCode='" + BMatCode + "'";
                        cmd = new SqlCommand(StrSql, con);
                        dr = cmd.ExecuteReader();
                        StockQty = 0;
                        if (dr.Read())
                        {
                            if (dr["Qty"] == DBNull.Value || dr["Qty"].ToString() == "")
                            {
                                StockQty = 0;
                            }
                            else
                            {
                                StockQty = Convert.ToDouble(dr["Qty"].ToString());
                            }
                        }

                        dr.Close();
                        con.Close();

       


                        OldQty = Convert.ToDouble(SW.SWGetTblFld("PrdQty", "Tbl_PrdEntJob", "ProductionNo", Convert.ToString(TxtLocCode.Text + TxtProdno.Text + '/' + TxtAccYear.Text), "","", "", ""));

                        OldQty = OldQty * Norms;


                        ActQty = (StockQty + OldQty) / Norms;
                        SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty,SystemIP)values('" + TxtJobCardNo.Text + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(ExpQty, 4) + "," + SW.STRndFormatNo((StockQty + OldQty), 4) + ",'" + MdlAuto.SystemIP + "' )");
                        if (Count == 0)
                        {

                            if (SW.STRndFormatNo(ExpQty, 4) > SW.STRndFormatNo((Convert.ToDouble(StockQty + OldQty)), 4))
                            {
                                TxtPrdQty.Text = "0";
                                TxtAccQty.Text = "0";
                                Count = 1;

                            }
                            else
                            {

                            }

                        }


                    }

                    if (Count == 1)
                    {
                        groupBox1.Visible = false;
                        GrpPopup.Visible = true;
                        GrpPopup.BringToFront();
                        DataTable DtPopup = new DataTable();
                        DtPopup = BL.PrdEntryStkChkNew("PopupNew", TxtLocCode.Text, "", "", "", "", "");
                        GridPopup.DataSource = DtPopup;
                        SW.SWRowHeaderNocomp(GridPopup);
                        GridPopup.AutoSizeCols();
                    }

                    con = SW.SwotConnection();
                    con.Open();
                    StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where  SystemIP='" + MdlAuto.SystemIP + "'  Group by JobCardNo,FgCode ";
                    cmd = new SqlCommand(StrSql, con);
                    dr = cmd.ExecuteReader();

                    if (dr.Read())
                    {
                        if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                        {
                            TxtStkQty.Text = "0";
                        }
                        else
                        {
                            /// TxtStkQty.Text = dr["MinQty"].ToString();

                        }
                    }
                    dr.Close();
                    con.Close();

                    SW.SWExecuteQuery("Delete from  Tbl_AssMinQty where SystemIP='" + MdlAuto.SystemIP + "' ");

                    if (Convert.ToDouble(TxtPrdQty.Text) > Convert.ToDouble(TxtStkQty.Text))
                    {
                        //  MessageBox.Show("Available Stock Is :" + TxtStkQty.Text , SW.strCompanyName);
                        TxtPrdQty.Text = "0";
                        return;
                    }
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStkQty_TextChanged(object sender, EventArgs e)
        {



        }

        private void label3_Click_1(object sender, EventArgs e)
        {

        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("MachineNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtMacName.Focus();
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

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MachineNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtMacName.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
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

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MachineNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtMacName.Focus();
                    }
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

        private void TxtOperationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Operator");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                    FrmV.ShowDialog(this);
                    TxtMacName.Focus();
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

        private void TxtOperationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Opertor");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                            FrmV.ShowDialog(this);
                            TxtMacName.Focus();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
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

        private void TxtOperationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Operator");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProdEntryNew");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        TxtMacName.Focus();
                    }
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



    }
}
