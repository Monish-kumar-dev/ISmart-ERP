using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmSupplierPoApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IncNo;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmSupplierPoApproval()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }   
               
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertSupplierPOApproval(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertSupplierPOApproval(StrFlagtype);
            }
        }

        private void InsertSupplierPOApproval(String Type)
        {

            int FirstLevelFlag = 0;
            int SecondLevelFlag = 0;
            int ThirdLevelFlag = 0;
            String FirstLevelApprovedName = "", SecondLevelApprovedName = "", ThirdLevelApprovedName = "";
            String FirstLevelApprovedDate = "", SecondLevelApprovedDate = "", ThirdLevelApprovedDate = "";
            String FirstLevelApprovalRemarks = "", SecondLevelApprovalRemarks = "", ThirdLevelApprovalRemarks = "";
            String Status = "";
            if (MdlAuto.StrApprovalStage == "1st Level")
            {
                if (CmbStatus.Text == "Approved")
                {
                    FirstLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    FirstLevelFlag = 1;
                    Status = "Not Approved";
                }
                SecondLevelFlag = 0;
                ThirdLevelFlag = 0;
                FirstLevelApprovedName = MdlAuto.StrUserName;
                SecondLevelApprovedName = "";
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = txtRemark1.Text;
                SecondLevelApprovalRemarks = "";
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                SecondLevelApprovedDate = "";
                ThirdLevelApprovedDate = "";
            }
            else if (MdlAuto.StrApprovalStage == "2nd Level")
            {
                FirstLevelFlag = 1;
                if (CmbStatus.Text == "Approved")
                {
                    SecondLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    SecondLevelFlag = 1;
                    Status = "Not Approved";
                }
                ThirdLevelFlag = 0;
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelApprovedBy", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag","1","","");
                SecondLevelApprovedName = MdlAuto.StrUserName;
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = txtRemark2.Text;
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelApprovedDate", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                ThirdLevelApprovedDate = "";
            }
            else if (MdlAuto.StrApprovalStage == "3rd Level")
            {
                FirstLevelFlag = 1;
                SecondLevelFlag = 1;
                if (CmbStatus.Text == "Approved")
                {
                    ThirdLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    ThirdLevelFlag = 1;
                    Status = "Not Approved";
                }
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelApprovedBy", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedName = MdlAuto.StrUserName;
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelApprovedDate", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedDate = SW.SWGetTblFld("SecondLevelApprovedDate", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovalRemarks = txtRemark3.Text;
            }
            DataTable Data = new DataTable();
            DataTable DataAllocate = new DataTable();
            DataRow Datarow = null;
            Data.Columns.Add(new DataColumn("PurchaseOrderNo", typeof(string)));
            Data.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            Data.Columns.Add(new DataColumn("Specification", typeof(string)));
            Data.Columns.Add(new DataColumn("RequiredQty", typeof(string)));
            Data.Columns.Add(new DataColumn("OrderQty", typeof(string)));
            Data.Columns.Add(new DataColumn("UOM", typeof(string)));
            Data.Columns.Add(new DataColumn("Rate", typeof(string)));
            Data.Columns.Add(new DataColumn("Amount", typeof(string)));
            Data.Columns.Add(new DataColumn("Purpose", typeof(string)));
            Data.Columns.Add(new DataColumn("Remarks", typeof(string)));
            Data.Columns.Add(new DataColumn("POApprovalNo", typeof(string)));
            Data.Columns.Add(new DataColumn("SecondLevelApprovalFlag", typeof(string)));
            Data.Columns.Add(new DataColumn("ThirdLevelApprovalFlag", typeof(string)));
            Data.Columns.Add(new DataColumn("SlNo", typeof(int)));
            
            for (int i = 0; i < GrdSupplierPO.Rows.Count - 1; i++)
            {
                Datarow = Data.NewRow();
                Datarow["POApprovalNo"] = TxtPOApprovalNo.Text + '/' + TxtPOAccountingYear.Text;
                Datarow["PurchaseOrderNo"] = TxtPurchaseOrderNo.Text+'/'+TxtAccountingYear.Text;
                Datarow["ItemCode"] = GrdSupplierPO.Rows[i].Cells[0].Value;
                Datarow["Specification"] = GrdSupplierPO.Rows[i].Cells[2].Value;
                Datarow["RequiredQty"] = GrdSupplierPO.Rows[i].Cells[3].Value;
                Datarow["OrderQty"] = GrdSupplierPO.Rows[i].Cells[4].Value;
                Datarow["UOM"] = GrdSupplierPO.Rows[i].Cells[5].Value;
                Datarow["Rate"] = GrdSupplierPO.Rows[i].Cells[6].Value;
                Datarow["Amount"] = GrdSupplierPO.Rows[i].Cells[7].Value;
                Datarow["Purpose"] = GrdSupplierPO.Rows[i].Cells[8].Value;
                Datarow["Remarks"] = GrdSupplierPO.Rows[i].Cells[9].Value;
                Datarow["SlNo"] = i + 1;
                Data.Rows.Add(Datarow);
                DataAllocate = Data;
            }
            dt = BL.SupplierPOApproval(TxtPOApprovalNo.Text + '/' +TxtPOAccountingYear.Text,TxtPurchaseOrderNo.Text + '/' + TxtAccountingYear.Text, TxtPOAccountingYear.Text, TxtPurchaseOrderDate.Text, 
                TxtSupplierCode.Text,TxtSupplierRefrenceNo.Text, TxtSupplierRefrenceDate.Text, TxtOurRefrenceNo.Text, TxtOurRefrenceDate.Text, 
                TxtValidUpto.Text, Convert.ToDouble(TxtPackingForwardingPercent.Text), Convert.ToDouble(TxtPackingForwardingAmt.Text),
                Convert.ToDouble(TxtEDPercent.Text), Convert.ToDouble(TxtEDAmt.Text), Convert.ToDouble(TxtCessPercent.Text),
                Convert.ToDouble(TxtCessAmt.Text), Convert.ToDouble(TxtSHCessPercent.Text), Convert.ToDouble(TxtSHCessAmt.Text),
                Convert.ToDouble(TxtTaxTypePercent.Text), Convert.ToDouble(TxtTaxTypeAmt.Text), CboTaxType.Text,
                Convert.ToDouble(TxtOtherCharges.Text), TxtPreparedBy.Text, TxtPaymentTerms.Text, TxtModeOfDespatch.Text, TxtDelivery.Text,
                Convert.ToDouble(TxtFreight.Text), TxtRemarks.Text, Convert.ToDouble(TxtSubTotal.Text), Convert.ToDouble(TxtNetAmount.Text),
                Convert.ToDouble(TxtRoundAmount.Text), Status, FirstLevelFlag, FirstLevelApprovedName,FirstLevelApprovedDate,FirstLevelApprovalRemarks,SecondLevelFlag,
                SecondLevelApprovedName,SecondLevelApprovedDate,SecondLevelApprovalRemarks,ThirdLevelFlag,ThirdLevelApprovedName,ThirdLevelApprovedDate,ThirdLevelApprovalRemarks,txtRemark.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                Type, DataAllocate, IncNo);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                digit();
                GrdSupplierPO.Rows.Clear();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                //AutoDepartmentCode();
                TxtPurchaseOrderNo.Focus();
                this.Close();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }


        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSupplierRefrenceDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtOurRefrenceDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtValidUpto.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblF1_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblF1_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    LblF1.Visible = true;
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

        private void TxtPurchaseOrderDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {

            //            SW.SWDate(keyascii, TxtPurchaseOrderDate);
            //            e.Handled = true;
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
            e.Handled = true;
        }

        private void TxtPurchaseOrderDate_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.IsDate(TxtPurchaseOrderDate.Text);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtEnquiryDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtEnquiryDate);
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

        private void TxtEnquiryDate_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(TxtEnquiryDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuotationDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtQuotationDate);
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

        private void TxtQuotationDate_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(TxtQuotationDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierRefrenceDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtSupplierRefrenceDate);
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

        private void TxtSupplierRefrenceDate_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(TxtSupplierRefrenceDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOurRefrenceDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtOurRefrenceDate);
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

        private void TxtOurRefrenceDate_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(TxtOurRefrenceDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidUpto_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtValidUpto);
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

        private void TxtValidUpto_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(TxtValidUpto.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
        private void SubTotal()
        {
            Double _Qty, _Rate, _Amount, TotalAmt;
            _Amount = 0; TotalAmt = 0;

            for (int i = 0; i < GrdSupplierPO.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdSupplierPO.Rows[i].Cells[4].Value);
                _Rate = Convert.ToDouble(GrdSupplierPO.Rows[i].Cells[6].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdSupplierPO.Rows[i].Cells[7].Value = Convert.ToDouble(_Amount);
                TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
            }
            TxtSubTotal.Text = (TotalAmt.ToString());
            CalculateNetTotal();
        }

        private void digit()
        {
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (TxtSHCessAmt.Text == "") TxtSHCessAmt.Text = "0.00";
            if (TxtEDAmt.Text == "") TxtEDAmt.Text = "0.00";
            if (TxtPackingForwardingAmt.Text == "") TxtPackingForwardingAmt.Text = "0.00";
            if (TxtTaxTypePercent.Text == "") TxtTaxTypePercent.Text = "0.00";
            if (TxtOtherCharges.Text == "") TxtOtherCharges.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (TxtNetAmount.Text == "") TxtNetAmount.Text = "0.00";
            if (TxtRoundAmount.Text == "") TxtRoundAmount.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
        }

        private void CalculateNetTotal()
        {
            digit();
            if (Convert.ToDouble(TxtSubTotal.Text) > 0)
            {

                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();

                if (TxtPackingForwardingPercent.Text != "0.00")
                {
                    Double PFPer = Convert.ToDouble(TxtPackingForwardingPercent.Text);
                    Double PFAmt = PFPer * ((Convert.ToDouble(TxtSubTotal.Text)) / 100);
                    TxtPackingForwardingAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                }

                if (TxtEDPercent.Text != "0.00")
                {
                    Double Edper = Convert.ToDouble(TxtEDPercent.Text);
                    Double Ed = Edper * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text)) / 100);
                    TxtEDAmt.Text = STCOM.STRndFormatNo(Ed, 2).ToString();
                }
                if (TxtCessPercent.Text != "0.00")
                {
                    float Cessper = float.Parse(TxtCessPercent.Text);
                    Double CessAmt = Cessper * ((Convert.ToDouble(TxtEDAmt.Text)) / 100);
                    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                }
                if (TxtSHCessPercent.Text != "0.00")
                {
                    float SHper = float.Parse(TxtSHCessPercent.Text);
                    Double ShAmt = SHper * ((Convert.ToDouble(TxtEDAmt.Text)) / 100);
                    TxtSHCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                }

                if (TxtTaxTypePercent.Text != "0.00")
                {
                    float TaxPer = float.Parse(TxtTaxTypePercent.Text);
                    Double TaxAmt = TaxPer * ((Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtEDAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtSHCessAmt.Text)) / 100);
                    TxtTaxTypeAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                }

                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtPackingForwardingAmt.Text) + Convert.ToDouble(TxtEDAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtSHCessAmt.Text) + Convert.ToDouble(TxtTaxTypeAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtOtherCharges.Text));
                TxtNetAmount.Text = NetAmt.ToString();
                TxtRoundAmount.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            }
            else
            {
                if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
                if (TxtSHCessAmt.Text == "") TxtSHCessAmt.Text = "0.00";
                if (TxtEDAmt.Text == "") TxtEDAmt.Text = "0.00";
                if (TxtPackingForwardingAmt.Text == "") TxtPackingForwardingAmt.Text = "0.00";
                if (TxtTaxTypePercent.Text == "") TxtTaxTypePercent.Text = "0.00";
                if (TxtOtherCharges.Text == "") TxtOtherCharges.Text = "0.00";
                if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
                if (TxtNetAmount.Text == "") TxtNetAmount.Text = "0.00";
                if (TxtRoundAmount.Text == "") TxtRoundAmount.Text = "0.00";
                if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            }
        }


      

        private void TxtSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("SupplierMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPO");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "SupplierMaster":
                    SW.SWComSearch("Select PartyCode,PartyName From Tbl_VendorHt where PartyType in('Supplier','Both) ", "SupplierMaster", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ItemMaster":
                    SW.SWComSearch("Select ItemCode,ItemName,Specification,UOM,Rate From Tbl_ItemMaster", "ItemMaster", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "Specification", "Specification", "UOM", "UOM", "Rate", "Rate", "", "", "", "", "", 0, "");
                    break;
               
                    //SW.SWComSearch(StrSql, "PurchaseOrder", "PurchaseOrderNo", "PurchaseOrderDate", this, "" + Where + "", "Purchase Order No", "Purchase Order Date", "Desc", "SupplierCode", "Supplier Code", "SupplierRefrenceNo", "Supplier RefrenceNo", "", "", "", "", "", "", "", 0, "");
                    //break;

            }
        }

        private void TxtSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SupplierMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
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

        private void TxtSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SupplierMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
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


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SupplierMaster":
                    TxtSupplierCode.Text = FrmView.listvar;
                    TxtSupplierName.Text = FrmView.ListSubVar;
                    break;

                case "ItemMaster":
                     int RowCount = GrdSupplierPO.RowCount;
                     if ((GrdSupplierPO.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdSupplierPO, FrmView.listvar, 0))
                        {
                            RowCount = GrdSupplierPO.RowCount;
                            GrdSupplierPO.Rows.Add();
                            GrdSupplierPO.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdSupplierPO.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdSupplierPO.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdSupplierPO.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                            GrdSupplierPO.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                            GrdSupplierPO.Rows[RowCount - 1].Cells[4].Selected = true;
                            GrdSupplierPO.CurrentCell = GrdSupplierPO.Rows[RowCount - 1].Cells[4];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdSupplierPO, FrmView.listvar, 0))
                        {
                            GrdSupplierPO.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdSupplierPO.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdSupplierPO.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdSupplierPO.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                            GrdSupplierPO.CurrentRow.Cells[6].Value = FrmView.ListSubVar3;
                            GrdSupplierPO.CurrentRow.Cells[4].Selected = true;
                            GrdSupplierPO.CurrentCell = GrdSupplierPO.CurrentRow.Cells[4];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
            }
        }

        private void TxtSPurchaseOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("PurchaseOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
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

        private void TxtSPurchaseOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PurchaseOrder");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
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

        private void TxtSPurchaseOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                  
                    Callsearch("PurchaseOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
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

        


        private void TxtPackingForwardingPercent_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPackingForwardingPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPackingForwardingPercent.Text)))
                    {
                        TxtPackingForwardingPercent.Text = "";
                        //TxtCess.Text = "";
                        TxtPackingForwardingPercent.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackingForwardingPercent_KeyPress(object sender, KeyPressEventArgs e)
        {                     
            try
            {
                SW.SWNumeric(TxtPackingForwardingPercent.Text, e);
                if (TxtPackingForwardingPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPackingForwardingPercent.Text)))
                    {
                        TxtPackingForwardingPercent.Text = "";
                        
                        TxtPackingForwardingPercent.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtPackingForwardingPercent.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEDPercent_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtEDPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtEDPercent.Text)))
                    {
                        TxtEDPercent.Text = "";
                        //TxtCess.Text = "";
                        TxtEDPercent.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtEDPercent.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEDPercent_Validating(object sender, CancelEventArgs e)
        {
            try
            {
                if (TxtEDPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtEDPercent.Text)))
                    {
                        TxtEDPercent.Text = "";
                        TxtEDPercent.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessPercent_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtCessPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtCessPercent.Text)))
                    {
                        TxtCessPercent.Text = "";
                        TxtCessPercent.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtCessPercent.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessPercent_Validating(object sender, CancelEventArgs e)
        {
            try
            {
                if (TxtCessPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtCessPercent.Text)))
                    {
                        TxtCessPercent.Text = "";
                        TxtCessPercent.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSHCessPercent_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSHCessPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSHCessPercent.Text)))
                    {
                        TxtSHCessPercent.Text = "";
                        TxtSHCessPercent.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtSHCessPercent.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSHCessPercent_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSHCessPercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSHCessPercent.Text)))
                    {
                        TxtSHCessPercent.Text = "";
                        TxtSHCessPercent.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTaxTypePercent_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtTaxTypePercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtTaxTypePercent.Text)))
                    {
                        TxtTaxTypePercent.Text = "";
                        TxtTaxTypePercent.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtTaxTypePercent.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTaxTypePercent_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTaxTypePercent.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtTaxTypePercent.Text)))
                    {
                        TxtTaxTypePercent.Text = "";
                        TxtTaxTypePercent.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOtherCharges_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                CalculateNetTotal();
                SW.SWNumeric(TxtOtherCharges.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                CalculateNetTotal();
                SW.SWNumeric(TxtFreight.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreight_Validating(object sender, CancelEventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtOtherCharges_Validating(object sender, CancelEventArgs e)
        {
            CalculateNetTotal();
        }

       
        private void GrdSupplierPO_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
             try
            {
                if (GrdSupplierPO.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("ItemMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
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

        private void GrdSupplierPO_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                 if (GrdSupplierPO.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdSupplierPO.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblInsertRow.Visible = true;
                
                if (Convert.ToString(GrdSupplierPO.CurrentRow.Cells[0].Value) == "" || GrdSupplierPO.CurrentRow.Cells[0].Value == null)
                {
                    GrdSupplierPO.CurrentRow.Cells[4].ReadOnly = true;
                    GrdSupplierPO.CurrentRow.Cells[6].ReadOnly = true;
                    GrdSupplierPO.CurrentRow.Cells[8].ReadOnly = true;
                    GrdSupplierPO.CurrentRow.Cells[9].ReadOnly = true;
                }
                else
                {
                    GrdSupplierPO.CurrentRow.Cells[4].ReadOnly = false;
                    GrdSupplierPO.CurrentRow.Cells[6].ReadOnly = false;
                    GrdSupplierPO.CurrentRow.Cells[8].ReadOnly = false;
                    GrdSupplierPO.CurrentRow.Cells[9].ReadOnly = false;
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupplierPO_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblInsertRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupplierPO_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSupplierPO, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdSupplierPO.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("ItemMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSupplierPO);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSupplierPO.Rows.Insert(GrdSupplierPO.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdSupplierPO);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupplierPO_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdSupplierPO.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPOApproval");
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

        private void GrdSupplierPO_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSupplierPO);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupplierPO_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSupplierPO);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label1, LblF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierRefrenceNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSupplierRefrenceNo.Text != "")
                {
                    String SupplierRefNo = SW.SWGet_Name("SupplierRefrenceNo", "Tbl_SupplierPOHt", "PurchaseOrderNo", TxtPurchaseOrderNo.Text + '/' + TxtAccountingYear.Text);
                    if (SupplierRefNo != TxtSupplierRefrenceNo.Text)
                    {
                        if (SW.ChkRepeatDataTwo("Tbl_SupplierPOHt", "PurchaseOrderNo", TxtPurchaseOrderNo.Text + '/' + TxtAccountingYear.Text, "SupplierRefrenceNo", TxtSupplierRefrenceNo.Text) == false)
                        {
                            TxtSupplierRefrenceNo.Text = "";
                            TxtSupplierRefrenceNo.Focus();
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

        private void TxtOurRefrenceNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtOurRefrenceNo.Text != "")
                {
                    String OurRefrenceNo = SW.SWGet_Name("OurRefrenceNo", "Tbl_SupplierPOHt", "PurchaseOrderNo", TxtPurchaseOrderNo.Text + '/' + TxtAccountingYear.Text);
                    if (OurRefrenceNo != TxtOurRefrenceNo.Text)
                    {
                        if (SW.ChkRepeatDataTwo("Tbl_SupplierPOHt", "PurchaseOrderNo", TxtPurchaseOrderNo.Text + '/' + TxtAccountingYear.Text, "OurRefrenceNo", TxtOurRefrenceNo.Text) == false)
                        {
                            TxtOurRefrenceNo.Text = "";
                            TxtOurRefrenceNo.Focus();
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

        private void TxtPurchaseOrderDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label3, LblDate, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPurchaseOrderDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierRefrenceDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSupplierRefrenceDate, LblDate, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierRefrenceDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSupplierRefrenceDate.Text != "")
                {
                    if (TxtSupplierRefrenceDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSupplierRefrenceDate.Text);
                        TxtSupplierRefrenceDate.Clear();
                        TxtSupplierRefrenceDate.Focus();
                    }
                    else
                    {
                        if (TxtSupplierRefrenceDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPurchaseOrderDate.Text), Convert.ToDateTime(TxtSupplierRefrenceDate.Text), "Purchase Order Date") == false)
                            {
                                TxtSupplierRefrenceDate.Text = "";
                                TxtSupplierRefrenceDate.Focus();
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSupplierRefrenceDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPurchaseOrderDate.Text), Convert.ToDateTime(TxtSupplierRefrenceDate.Text), "Purchase Order Date") == false)
                    {
                        TxtSupplierRefrenceDate.Text = "";
                        TxtSupplierRefrenceDate.Focus();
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

        private void TxtOurRefrenceDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtOurRefrenceDate, LblDate, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOurRefrenceDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtOurRefrenceDate.Text != "")
                {
                    if (TxtOurRefrenceDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtOurRefrenceDate.Text);
                        TxtOurRefrenceDate.Clear();
                        TxtOurRefrenceDate.Focus();
                    }
                    else
                    {
                        if (TxtOurRefrenceDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Our Reference Date", Convert.ToDateTime(TxtPurchaseOrderDate.Text), Convert.ToDateTime(TxtOurRefrenceDate.Text), "Purchase Order Date") == false)
                            {
                                TxtOurRefrenceDate.Text = "";
                                TxtOurRefrenceDate.Focus();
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtOurRefrenceDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Our Reference Date", Convert.ToDateTime(TxtPurchaseOrderDate.Text), Convert.ToDateTime(TxtOurRefrenceDate.Text), "Purchase Order Date") == false)
                    {
                        TxtOurRefrenceDate.Text = "";
                        TxtOurRefrenceDate.Focus();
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

        private void TxtValidUpto_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtValidUpto, LblDate, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidUpto_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtValidUpto.Text != "")
                {
                    if (TxtValidUpto.Text.Length < 10)
                    {
                        SW.IsDate(TxtValidUpto.Text);
                        TxtValidUpto.Clear();
                        TxtValidUpto.Focus();
                    }
                    else
                    {
                        if (TxtValidUpto.Text != "")
                        {
                            if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPurchaseOrderDate.Text), Convert.ToDateTime(TxtValidUpto.Text), "Purchase Order Date") == false)
                            {
                                TxtValidUpto.Text = "";
                                TxtValidUpto.Focus();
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

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtValidUpto.Text != "")
                {
                    if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPurchaseOrderDate.Text), Convert.ToDateTime(TxtValidUpto.Text), "Purchase Order Date") == false)
                    {
                        TxtValidUpto.Text = "";
                        TxtValidUpto.Focus();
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

        private void BtnApproved_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Save";
                CmbStatus.Text = "Approved";
                if (SW.ValidateForm(this))
                {
                    ChangeRecord(StrAction);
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Save";
                CmbStatus.Text = "Not-Approved";

                if (SW.ValidateForm(this))
                {
                    ChangeRecord(StrAction);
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    digit();
                    GrdSupplierPO.Rows.Clear();
                    StrAction = "Save";
                    TxtPurchaseOrderNo.Focus();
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

        private void FrmSupplierPoApproval_FormClosing(object sender, FormClosingEventArgs e)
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
                //FrmApprovalList ApprovalList = new FrmApprovalList();
                //ApprovalList.ShowDialog();
                //ApprovalList.BringToFront();
                //e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSupplierPoApproval_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSupplierPO);
                SW.SWRowHeaderNo(GrdSupplierPO);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //TxtPurchaseOrderNo.Focus();
                //TxtPurchaseOrderDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                //TxtPurchaseOrderNo.Focus();
                FillApproval();
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_SupplierPOHtApproval", "IncNo", "", "AccountingYear", MdlAuto.StrAccYear, "");
            TxtPOApprovalNo.Text = "POA" + Convert.ToString(String.Format("{0:D4}", IncNo));
            TxtPOAccountingYear.Text = MdlAuto.StrAccYear;
        }
        private void FillApproval()
        {
            String[] Sps = (MdlAuto.StrPoNo).Split('/');
            TxtPurchaseOrderNo.Text = Sps[0];
            TxtAccountingYear.Text = Sps[1];
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
            if (MdlAuto.StrApprovalStage == "1st Level")
            {
                txtRemark1.Focus();
                txtApproved1.Text = EmployeeName;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved2.Visible = false;
                LblApprovedBy2.Visible = false;
                txtRemark2.Visible = false;
                LblRemarksReson2.Visible = false;
                txtRemark3.Visible = false;
                LblApprovedBy3.Visible = false;
                DisplayHd("SelectHt");
                DisplayDt("SelectDt");
            }
            else if (MdlAuto.StrApprovalStage == "2nd Level")
            {
                txtRemark2.Focus();
                txtApproved2.Text = EmployeeName;
                txtApproved2.Visible = true;
                txtRemark2.Visible = true;
                LblApprovedBy2.Visible = true;
                LblRemarksReson2.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark3.Visible = false;
                LblApprovedBy3.Visible = false;
                String Approved1 = SW.SWGetTblFld("FirstLevelApprovedBy", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1","","");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                String POApprovalNo = SW.SWGetTblFld("POApprovalNo", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                DisplayHtTable1(POApprovalNo,"SelectHt");
                DisplayDtTable1(POApprovalNo,"SelectDt");
            }
            else if (MdlAuto.StrApprovalStage == "3rd Level")
            {
                txtApproved3.Text = EmployeeName;
                txtApproved2.Visible = true;
                txtRemark2.Visible = true;
                LblApprovedBy2.Visible = true;
                LblRemarksReson2.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark.Visible = true;
                LblRemark3.Visible = true;
                txtApproved3.Visible = true;
                LblApprovedBy3.Visible = true;
                txtRemark3.Visible = true;
                LblRemarksReson3.Visible = true;
                String Approved1 = SW.SWGetTblFld("FirstLevelApprovedBy", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "FirstLevelApprovalFlag", "1", "", "");
                String Approved2 = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "SecondLevelApprovalFlag", "1", "", "");
                String EmployeeCode2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved2);
                txtApproved2.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode2);
                txtRemark2.Text = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "SecondLevelApprovalFlag", "1", "", "");
                String POApprovalNo = SW.SWGetTblFld("POApprovalNo", "Tbl_SupplierPOHtApproval", "PurchaseOrderNo", MdlAuto.StrPoNo, "SecondLevelApprovalFlag", "1", "", "");
                DisplayHtTable1(POApprovalNo, "SelectHt");
                DisplayDtTable1(POApprovalNo, "SelectDt");
            }
        }

        public void DisplayHd(String Type)
        {
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("USPS_SupplierPO", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@Type", "SelectHt");
            cmd.Parameters.AddWithValue("@PurchaseOrderNo", MdlAuto.StrPoNo);
            TheReader = cmd.ExecuteReader();
            while (TheReader.Read())
            {
                if (TheReader["PurchaseOrderDate"].ToString() == "")
                {
                    TxtPurchaseOrderDate.Text = "";
                }
                else
                {
                    TxtPurchaseOrderDate.Text = Convert.ToDateTime(TheReader["PurchaseOrderDate"].ToString()).ToString("dd/MM/yyyy");
                }
                TxtSupplierCode.Text = TheReader["SupplierCode"].ToString();
                TxtSupplierName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHt", "PartyCode", TxtSupplierCode.Text);
                TxtAccountingYear.Text = TheReader["AccountingYear"].ToString();
                TxtSupplierRefrenceNo.Text = TheReader["SupplierRefrenceNo"].ToString();
                if (TheReader["SupplierRefrenceDate"].ToString() == "")
                {
                    TxtSupplierRefrenceDate.Text = "";
                }
                else
                {
                    TxtSupplierRefrenceDate.Text = Convert.ToDateTime(TheReader["SupplierRefrenceDate"].ToString()).ToString("dd/MM/yyyy");
                }
                TxtOurRefrenceNo.Text = TheReader["OurRefrenceNo"].ToString();
                if (TheReader["OurRefrenceDate"].ToString() == "")
                {
                    TxtOurRefrenceDate.Text = "";
                }
                else
                {
                    TxtOurRefrenceDate.Text = Convert.ToDateTime(TheReader["OurRefrenceDate"].ToString()).ToString("dd/MM/yyyy");
                }
                if (TheReader["ValidUpto"].ToString() == "")
                {
                    TxtValidUpto.Text = "";
                }
                else
                {
                    TxtValidUpto.Text = Convert.ToDateTime(TheReader["ValidUpto"].ToString()).ToString("dd/MM/yyyy");
                }
                TxtPackingForwardingPercent.Text = TheReader["PackingForwardingPercent"].ToString();
                TxtPackingForwardingAmt.Text = TheReader["PackingForwardingAmt"].ToString();
                TxtEDPercent.Text = TheReader["EDPercent"].ToString();
                TxtEDAmt.Text = TheReader["EDAmt"].ToString();
                TxtCessPercent.Text = TheReader["CessPercent"].ToString();
                TxtCessAmt.Text = TheReader["CessAmt"].ToString();
                TxtSHCessPercent.Text = TheReader["SHCessPercent"].ToString();
                TxtSHCessAmt.Text = TheReader["SHCessAmt"].ToString();
                TxtTaxTypePercent.Text = TheReader["TaxTypePercent"].ToString();
                TxtTaxTypeAmt.Text = TheReader["TaxTypeAmt"].ToString();
                CboTaxType.Text = TheReader["CboTaxType"].ToString();
                TxtOtherCharges.Text = TheReader["OtherCharges"].ToString();
                TxtPreparedBy.Text = TheReader["PreparedBy"].ToString();
                TxtPaymentTerms.Text = TheReader["PaymentTerms"].ToString();
                TxtModeOfDespatch.Text = TheReader["ModeOfDespatch"].ToString();
                TxtDelivery.Text = TheReader["Delivery"].ToString();
                TxtFreight.Text = TheReader["Freight"].ToString();
                TxtRemarks.Text = TheReader["Remarks"].ToString();
                TxtSubTotal.Text = TheReader["SubTotal"].ToString();
                TxtNetAmount.Text = TheReader["NetAmount"].ToString();
                TxtRoundAmount.Text = TheReader["RoundAmount"].ToString();
            }
        }
        public void DisplayDt(String Type)
        {
            GrdSupplierPO.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("USPS_SupplierPO", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@Type", "SelectDt");
            cmd.Parameters.AddWithValue("@PurchaseOrderNo", MdlAuto.StrPoNo);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                GrdSupplierPO.Rows.Clear();

                while (TheReader.Read())
                {
                    GrdSupplierPO.Rows.Add();
                    GrdSupplierPO.Rows[row].Cells[0].Value = TheReader["ItemCode"].ToString();
                    GrdSupplierPO.Rows[row].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemMaster", "ItemCode", TheReader["ItemCode"].ToString());
                    GrdSupplierPO.Rows[row].Cells[2].Value = TheReader["Specification"].ToString();
                    GrdSupplierPO.Rows[row].Cells[3].Value = TheReader["RequiredQty"].ToString();
                    GrdSupplierPO.Rows[row].Cells[4].Value = TheReader["OrderQty"].ToString();
                    GrdSupplierPO.Rows[row].Cells[5].Value = TheReader["UOM"].ToString();
                    GrdSupplierPO.Rows[row].Cells[6].Value = TheReader["Rate"].ToString();
                    GrdSupplierPO.Rows[row].Cells[7].Value = TheReader["Amount"].ToString();
                    GrdSupplierPO.Rows[row].Cells[8].Value = TheReader["Purpose"].ToString();
                    GrdSupplierPO.Rows[row].Cells[9].Value = TheReader["Remarks"].ToString();
                    row += 1;
                }
                SubTotal();
            }
 
        }
        public void DisplayHtTable1(String POApprovalNo,String Type)
        {
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("USPS_SupplierPOApproval", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@Type", Type);
            cmd.Parameters.AddWithValue("@POApprovalNo", POApprovalNo);
            TheReader = cmd.ExecuteReader();
            while (TheReader.Read())
            {
                if (TheReader["PurchaseOrderDate"].ToString() == "")
                {
                    TxtPurchaseOrderDate.Text = "";
                }
                else
                {
                    TxtPurchaseOrderDate.Text = Convert.ToDateTime(TheReader["PurchaseOrderDate"].ToString()).ToString("dd/MM/yyyy");
                }
                TxtSupplierCode.Text = TheReader["SupplierCode"].ToString();
                TxtSupplierName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHt", "PartyCode", TxtSupplierCode.Text);
                TxtAccountingYear.Text = TheReader["AccountingYear"].ToString();
                TxtSupplierRefrenceNo.Text = TheReader["SupplierRefrenceNo"].ToString();
                if (TheReader["SupplierRefrenceDate"].ToString() == "")
                {
                    TxtSupplierRefrenceDate.Text = "";
                }
                else
                {
                    TxtSupplierRefrenceDate.Text = Convert.ToDateTime(TheReader["SupplierRefrenceDate"].ToString()).ToString("dd/MM/yyyy");
                }
                TxtOurRefrenceNo.Text = TheReader["OurRefrenceNo"].ToString();
                if (TheReader["OurRefrenceDate"].ToString() == "")
                {
                    TxtOurRefrenceDate.Text = "";
                }
                else
                {
                    TxtOurRefrenceDate.Text = Convert.ToDateTime(TheReader["OurRefrenceDate"].ToString()).ToString("dd/MM/yyyy");
                }
                if (TheReader["ValidUpto"].ToString() == "")
                {
                    TxtValidUpto.Text = "";
                }
                else
                {
                    TxtValidUpto.Text = Convert.ToDateTime(TheReader["ValidUpto"].ToString()).ToString("dd/MM/yyyy");
                }
                TxtPackingForwardingPercent.Text = TheReader["PackingForwardingPercent"].ToString();
                TxtPackingForwardingAmt.Text = TheReader["PackingForwardingAmt"].ToString();
                TxtEDPercent.Text = TheReader["EDPercent"].ToString();
                TxtEDAmt.Text = TheReader["EDAmt"].ToString();
                TxtCessPercent.Text = TheReader["CessPercent"].ToString();
                TxtCessAmt.Text = TheReader["CessAmt"].ToString();
                TxtSHCessPercent.Text = TheReader["SHCessPercent"].ToString();
                TxtSHCessAmt.Text = TheReader["SHCessAmt"].ToString();
                TxtTaxTypePercent.Text = TheReader["TaxTypePercent"].ToString();
                TxtTaxTypeAmt.Text = TheReader["TaxTypeAmt"].ToString();
                CboTaxType.Text = TheReader["CboTaxType"].ToString();
                TxtOtherCharges.Text = TheReader["OtherCharges"].ToString();
                TxtPreparedBy.Text = TheReader["PreparedBy"].ToString();
                TxtPaymentTerms.Text = TheReader["PaymentTerms"].ToString();
                TxtModeOfDespatch.Text = TheReader["ModeOfDespatch"].ToString();
                TxtDelivery.Text = TheReader["Delivery"].ToString();
                TxtFreight.Text = TheReader["Freight"].ToString();
                TxtRemarks.Text = TheReader["Remarks"].ToString();
                TxtSubTotal.Text = TheReader["SubTotal"].ToString();
                TxtNetAmount.Text = TheReader["NetAmount"].ToString();
                TxtRoundAmount.Text = TheReader["RoundAmount"].ToString();
            }
        }
        public void DisplayDtTable1(String POApprovalNo, String Type)
        {
            GrdSupplierPO.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("USPS_SupplierPOApproval", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@POApprovalNo", POApprovalNo);
            cmd.Parameters.AddWithValue("@Type", Type);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                GrdSupplierPO.Rows.Clear();

                while (TheReader.Read())
                {
                    GrdSupplierPO.Rows.Add();
                    GrdSupplierPO.Rows[row].Cells[0].Value = TheReader["ItemCode"].ToString();
                    GrdSupplierPO.Rows[row].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemMaster", "ItemCode", TheReader["ItemCode"].ToString());
                    GrdSupplierPO.Rows[row].Cells[2].Value = TheReader["Specification"].ToString();
                    GrdSupplierPO.Rows[row].Cells[3].Value = TheReader["RequiredQty"].ToString();
                    GrdSupplierPO.Rows[row].Cells[4].Value = TheReader["OrderQty"].ToString();
                    GrdSupplierPO.Rows[row].Cells[5].Value = TheReader["UOM"].ToString();
                    GrdSupplierPO.Rows[row].Cells[6].Value = TheReader["Rate"].ToString();
                    GrdSupplierPO.Rows[row].Cells[7].Value = TheReader["Amount"].ToString();
                    GrdSupplierPO.Rows[row].Cells[8].Value = TheReader["Purpose"].ToString();
                    GrdSupplierPO.Rows[row].Cells[9].Value = TheReader["Remarks"].ToString();
                    row += 1;
                }
                SubTotal();
            }
        }

        private void GrdSupplierPO_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        
        
       
       

        

  

         
    }
}
