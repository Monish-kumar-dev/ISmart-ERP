using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;

namespace SWOT_MFG
{
    public partial class FrmRandDSupQuot : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;

        public FrmRandDSupQuot()
        {
            InitializeComponent();
        }

        //Form Load
        private void FrmRandDSupQuot_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdSupQuot);
                SW.SWGridColor(GrdSuppQuotEnq);
                SW.SWRowHeaderNo(GrdSupQuot);
                SW.SWRowHeaderNo(GrdSuppQuotEnq);
                DTP1.Value = DateTime.Now;
                DTP2.Value = DateTime.Now;
                DTP3.Value = DateTime.Now;
                SW.SetFunctionalrights("R & D", "Supplier Quotation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtSuppCode.Focus(); 
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

            
        }
        private void FillGrid()
        {
            GrdSuppQuotEnq.Rows.Clear();
            DataTable DT = new DataTable();
            DT = BL.RnDSelectSupQuot("FillGrid", "", "", "");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSuppQuotEnq.Rows.Add();
                    GrdSuppQuotEnq.Rows[i].Cells[0].Value = DT.Rows[i]["QuotationNo"].ToString();
                    GrdSuppQuotEnq.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                    GrdSuppQuotEnq.Rows[i].Cells[2].Value = DT.Rows[i]["EnquiryNo"].ToString();
                    GrdSuppQuotEnq.Rows[i].Cells[3].Value = DT.Rows[i]["SupplierCode"].ToString();
                    GrdSuppQuotEnq.Rows[i].Cells[4].Value = DT.Rows[i]["SupplierName"].ToString();
                    GrdSuppQuotEnq.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdSuppQuotEnq.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                }
            }
        }

        //Form Key Press
        private void FrmRandDSupQuot_KeyPress(object sender, KeyPressEventArgs e)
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

        //Change the Record
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        //Code Generation for Quotation No
        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_RnDSupQuotHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtQuotNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtQuotDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
            }
        }

        //Insert data to Table
        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocationCode.Text + TxtQuotNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("QuotationNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("DiscountPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdSupQuot.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["QuotationNo"] = Convert.ToString(com);
                DRow["SubGroupCode"] = Convert.ToString(GrdSupQuot.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GrdSupQuot.Rows[i].Cells[2].Value);
                DRow["Qty"] = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[4].Value);
                DRow["UOM"] = Convert.ToString(GrdSupQuot.Rows[i].Cells[5].Value);
                DRow["Rate"] = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[6].Value);
                DRow["DiscountPer"] = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[7].Value);
                DRow["DiscountAmount"] = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[8].Value);
                DRow["Amount"] = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[9].Value);
                DRow["Remarks"] = Convert.ToString(GrdSupQuot.Rows[i].Cells[10].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }

            DtInsert = BL.RnDSupQuotHdinsert(com.ToString(), TxtAccYear.Text, TxtQuotDate.Text, TxtQuotNo.Text,
                TxtEnqNo.Text, TxtEnqDate.Text, TxtSuppCode.Text, TxtSuppName.Text, TxtQuotRefNo.Text,
                TxtQuotRefDate.Text, TxtKindAttn.Text, TxtPrice.Text, TxtPack.Text,
                TxtSalesTax.Text, TxtForward.Text,TxtEd.Text,TxtDelivery.Text,TxtInsurance.Text,
                TxtPayment.Text, TxtTotal.Text, TxtLocationCode.Text,SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                FlagType, DtAllocate);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error"||ErrorResult=="No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdSupQuot.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("R & D", "Supplier Quotation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //TxtboxClear();
                FillGrid(); SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        //Delete data from Table
        private void DeleteTable()
        {
            try
            {
                string QuotationNo = TxtLocationCode.Text + TxtQuotNo.Text + '/' + TxtAccYear.Text;
                DataTable DT = BL.RnDSelectSupQuot("Delete", QuotationNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Call Search
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "RnDSuppQuot":
                        SW.SWComSearch("select A.QuotationNo,A.QuotationDate,A.EnquiryNo,A.EnquiryDate,A.SupplierCode,B.PartyName as SupplierName from Tbl_RnDSupQuotHd A,Tbl_VendorHd B where A.SupplierCode = B.PartyCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "RnDSuppQuot", "QuotationNo", "QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "EnquiryNo", "Enquiry No", "EnquiryDate", "Enquiry Date", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", 0, "");
                        break;

                    case "SupEnquiry":
                        SW.SWComSearch("select A.EnqNo,A.EnqDate,A.SuppCode,B.PartyName from Tbl_RnDSupEnqHd A,Tbl_VendorHd B where A.SuppCode = B.PartyCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and EnqNo not in (Select EnquiryNo from Tbl_RnDSupQuotHd)", "SupEnquiry", "EnqNo", "EnqDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "SuppCode", "Supplier Code", "PartyName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Group":
                    //    SW.SWComSearch("select GroupCode,GroupName,MaterialCode,MaterialName,Qty,UOM from Tbl_SupEnqDt", "Group", "GroupCode", "GroupName", this, "", "Group Code", "Group Name", "Desc", "MaterialCode", "Material Code", "MaterialName", "Material Name", "Qty", "Quantity", "UOM", "UOM", "", "", "", 0, "");
                    //    break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Show Records
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "RnDSuppQuot":
                        TxtSQuotNo.Text = FrmView.listvar;
                        break;

                    case "SupEnquiry":

                        TxtEnqNo.Text = FrmView.listvar;
                        TxtEnqDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtSuppCode.Text = FrmView.ListSubVar1;
                        TxtSuppName.Text = FrmView.ListSubVar2;
                        DataTable DT = BL.SelectSupEnqRnd("SelectDt", FrmView.listvar, "", "");
                        if(DT.Rows.Count > 0)
                        {
                            GrdSupQuot.Rows.Clear();
                            for(int i=0;i<DT.Rows.Count ; i++)
                            {
                                GrdSupQuot.Rows.Add();
                                GrdSupQuot.Rows[i].Cells[0].Value = DT.Rows[i]["SubGroupCode"].ToString();
                                GrdSupQuot.Rows[i].Cells[1].Value = DT.Rows[i]["SubGroupName"].ToString();
                                GrdSupQuot.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                                GrdSupQuot.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                                GrdSupQuot.Rows[i].Cells[4].Value = DT.Rows[i]["Qty"].ToString();
                                GrdSupQuot.Rows[i].Cells[5].Value = DT.Rows[i]["UOM"].ToString();
                            }
                        }
                        TxtQuotRefNo.Focus();
                        break;

                    case "Group":
                        int RowCount = GrdSupQuot.RowCount;
                        if ((GrdSupQuot.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSupQuot, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                RowCount = GrdSupQuot.RowCount;
                                GrdSupQuot.Rows.Add();
                                GrdSupQuot.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdSupQuot.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdSupQuot.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdSupQuot.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GrdSupQuot.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                                GrdSupQuot.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar4;
                                GrdSupQuot.Rows[RowCount - 1].Cells[6].Selected = true;
                                GrdSupQuot.CurrentCell = GrdSupQuot.Rows[RowCount - 1].Cells[6];
                            }

                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSupQuot, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                //GrdSupQut.Rows.Add();
                                int Count = GrdSupQuot.RowCount;
                                GrdSupQuot.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdSupQuot.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdSupQuot.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdSupQuot.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                                GrdSupQuot.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                                GrdSupQuot.CurrentRow.Cells[5].Value = FrmView.ListSubVar4;
                                GrdSupQuot.CurrentRow.Cells[6].Selected = true;
                                GrdSupQuot.CurrentCell = GrdSupQuot.CurrentRow.Cells[6];
                            }

                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtEnqNo.Focus();
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Display Header values
        public void DisplayHeaderTable(String QuotationNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.RnDSelectSupQuot("SelectHd", QuotationNo, "", "");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToString(dt.Rows[0]["QuotationDate"]) == "")
                    {
                        TxtQuotDate.Text = "";
                    }
                    else
                    {
                        TxtQuotDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtEnqNo.Text = dt.Rows[0]["EnquiryNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EnquiryDate"]) == "")
                    {
                        TxtEnqDate.Text = "";
                    }
                    else
                    {
                        TxtEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSuppCode.Text = dt.Rows[0]["SupplierCode"].ToString();
                    TxtSuppName.Text = dt.Rows[0]["SupplierName"].ToString();
                    TxtQuotRefNo.Text = dt.Rows[0]["QuotationRefNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["QuotationRefDate"]) == "")
                    {
                        TxtQuotRefDate.Text = "";
                    }
                    else
                    {
                        TxtQuotRefDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationRefDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtKindAttn.Text = dt.Rows[0]["KindAttn"].ToString();
                    TxtPrice.Text = dt.Rows[0]["Price"].ToString();
                    TxtPack.Text = dt.Rows[0]["Packing"].ToString();
                    TxtSalesTax.Text = dt.Rows[0]["SalesTax"].ToString();
                    TxtForward.Text = dt.Rows[0]["Forwarding"].ToString();
                    TxtEd.Text = dt.Rows[0]["ED"].ToString();
                    TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                    TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                    TxtPayment.Text = dt.Rows[0]["Payment"].ToString();
                    TxtTotal.Text = dt.Rows[0]["Total"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string QuotationNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.RnDSelectSupQuot("SelectDt", QuotationNo, "", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSupQuot.Rows.Add();
                        GrdSupQuot.Rows[i].Cells[0].Value = dt.Rows[i]["SubGroupCode"].ToString();
                        GrdSupQuot.Rows[i].Cells[1].Value = dt.Rows[i]["SubGroupName"].ToString();
                        GrdSupQuot.Rows[i].Cells[2].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdSupQuot.Rows[i].Cells[3].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdSupQuot.Rows[i].Cells[4].Value = dt.Rows[i]["Qty"].ToString();
                        GrdSupQuot.Rows[i].Cells[5].Value = dt.Rows[i]["UOM"].ToString();
                        GrdSupQuot.Rows[i].Cells[6].Value = dt.Rows[i]["Rate"].ToString();
                        GrdSupQuot.Rows[i].Cells[7].Value = dt.Rows[i]["DiscountPer"].ToString();
                        GrdSupQuot.Rows[i].Cells[8].Value = dt.Rows[i]["DiscountAmount"].ToString();
                        GrdSupQuot.Rows[i].Cells[9].Value = dt.Rows[i]["Amount"].ToString();
                        GrdSupQuot.Rows[i].Cells[10].Value = dt.Rows[i]["Remarks"].ToString();
                        GrdSupQuot.Rows[i].Cells[10].Selected = true;
                        GrdSupQuot.CurrentCell = GrdSupQuot.Rows[i].Cells[10];
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Quotation No KeyPress For Call F1 Search
        private void TxtQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Quotation No Valiodated
        private void TxtQuotNo_Validated(object sender, EventArgs e)
        {
            if (TxtQuotNo.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatData("Tbl_RnDSupQuotHd", "QuotationNo", TxtQuotNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtQuotNo.Text = "";
                        TxtQuotNo.Focus();
                    }
                }
            }
        }

        //Quotation Date Key Press
        private void TxtQuotDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtQuotDate);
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

        ////Enquiry No Enter For F1 Lable Show
        private void TxtEnqNo_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                SW.VisibleF1Hlp(lblS3, LblHelp, 0);
            }
        }

        //Enquiry No KeyPress For Call F1 Search
        private void TxtEnqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((StrAction == "save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupEnquiry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        //Enquiry Date Leave For Date Lable Hide
        private void TxtEnqDate_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (TxtEnqDate.Text != "")
            {
                if (TxtQuotRefDate.Text.Length < 10)
                {
                    SW.IsDate(TxtEnqDate.Text);
                    TxtEnqDate.Clear();
                    TxtEnqDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Quotation Date") == false)
                    {
                        TxtEnqDate.Clear();
                        TxtEnqDate.Focus();
                    }
                }
            }
        }

        //Enquiry Date Key Press
        private void TxtEnqDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEnqDate);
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

        //Cann't change the supplier name 
        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Cann't change the supplier code
        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Quotation Ref Date Enter For Date Lable Show
        private void TxtQuotRefDate_Enter(object sender, EventArgs e)
        {
            LblDate.Visible = true;
            SW.VisibleF1Hlp(DTP3, LblDate, 0);
        }

        //Quotation Ref Date Leave For Date Lable Hide
        private void TxtQuotRefDate_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (TxtQuotRefDate.Text != "")
            {
                if (TxtQuotRefDate.Text.Length < 10)
                {
                    SW.IsDate(TxtQuotRefDate.Text);
                    TxtQuotRefDate.Clear();
                    TxtQuotRefDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChk("Quotation Referance Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtQuotRefDate.Text), "Quotation Date") == false)
                    {
                        TxtQuotRefDate.Clear();
                        TxtQuotRefDate.Focus();
                    }
                }
            }
        }

        //Quotation Ref Date Key Press
        private void TxtQuotRefDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtQuotRefDate);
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

        //calculate amount and total
        private void CalTotal()
        {
            Double _Qty, _Rate, _Amount, _GridAmount,  _DiscountPer, _DiscountAmt, _TotalAmt;
             _TotalAmt = 0;

            for (int i = 0; i < GrdSupQuot.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[4].Value);
                _Rate = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[6].Value);
                _DiscountPer = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[7].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate); 
                GrdSupQuot.Rows[i].Cells[9].Value = Convert.ToDouble(_Amount);
                _DiscountAmt = (_Amount * _DiscountPer / 100);
                GrdSupQuot.Rows[i].Cells[8].Value = _DiscountAmt.ToString();

                GrdSupQuot.Rows[i].Cells[9].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSupQuot.Rows[i].Cells[9].Value);
                _GridAmount = _GridAmount - _DiscountAmt;
                GrdSupQuot.Rows[i].Cells[9].Value = _GridAmount;
                _TotalAmt = _TotalAmt + _GridAmount;

            }
            TxtTotal.Text = _TotalAmt.ToString();
        }

        //calculate amount and total
        private void GrdSupQut_KeyUp(object sender, KeyEventArgs e)
        {
            try
            {
                CalTotal();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Cnn't change the total textbox
        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtQuotRefNo_Validated(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (TxtQuotRefNo.Text != "")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("QuotationRefNo", "Tbl_RnDSupQuotHd", "SupplierCode", TxtSuppCode.Text, "AccYear", TxtAccYear.Text, "QuotationRefNo", TxtQuotRefNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Quotation Ref No Already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtQuotRefNo.Clear();
                            TxtQuotRefNo.Focus();
                        }
                    }
                }
            }
        }

       

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }
        private void FrmRandDSupQuot_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Supplier Quotation");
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
                if (TxtSuppCode.Text == "")
                {
                    MessageBox.Show("Supplier Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtSuppCode.Focus();
                }
                else
                {
                    if (SW.SWGridValidate(GrdSupQuot))
                    {
                        for (int i = 0; i < GrdSupQuot.RowCount - 1; i++)
                        {
                            int Count = 0;
                            for (int j = 0; j < GrdSupQuot.ColumnCount; j++)
                            {
                                if (Convert.ToString(GrdSupQuot.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupQuot.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupQuot.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupQuot.Rows[i].Cells[j].Value) == "")
                                {
                                    Count++;
                                    if (GrdSupQuot.ColumnCount == Count)
                                    {
                                        MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                        GrdSupQuot.Focus();
                                        GrdSupQuot.Rows[i].Cells[0].Selected = true;
                                        GrdSupQuot.CurrentCell = GrdSupQuot.Rows[i].Cells[0];
                                        return;
                                    }

                                }
                            }
                        }
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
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

        private void GrdSupQuot_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSupQuot.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                //LblRowIns.Visible = true;
                if (GrdSupQuot.RowCount > 1)
                {
                    LblDel.Visible = true;
                }
                else
                {
                    LblDel.Visible = false;
                }
                LblIns.Visible = true;
                if (GrdSupQuot.CurrentCell.ColumnIndex == 6 || GrdSupQuot.CurrentCell.ColumnIndex == 7)
                {
                    CalTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            

        }

        private void GrdSupQuot_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                    if (GrdSupQuot.RowCount > 1)
                    {
                        LblDel.Visible = true;
                    }

                    else
                    {
                        LblDel.Visible = false;
                    }
                
                CalTotal();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdSupQuot_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSupQuot, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdSupQuot.CurrentCell.ColumnIndex == 0)
                    {
                        //Callsearch("Group");
                        //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                        //FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                else if (e.KeyCode == Keys.F2)
                {
                    if (GrdSupQuot.RowCount > 1)
                    {
                        SW.STRowDelete(GrdSupQuot);
                    }
                }
                //else if (e.KeyCode == Keys.F3)
                //{
                //    DataGridViewRow DataGrid = new DataGridViewRow();
                //    GrdSupQut.Rows.Insert(GrdSupQut.CurrentRow.Index, DataGrid);
                //}

                SW.SWRowHeaderNo(GrdSupQuot);
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdSupQuot_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSupQuot);
        }

        private void TxtQuotDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           
        }
        
        private void TxtQuotDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtQuotDate.Text != "")
                {
                    if (TxtQuotDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtQuotDate.Text);
                        TxtQuotDate.Clear();
                        TxtQuotDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("Quotation Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtQuotDate.Text), "Enquiry Date") == false)
                        {
                            TxtQuotDate.Text = "";
                            TxtQuotDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnqNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("SupEnquiry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                FrmV.Show(this);
            }
        }

        private void TxtEnqNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SupEnquiry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Supplier Quotation");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSupQuot.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtEnqNo.Focus();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    //ChkWithSchedule.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSQuotNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RnDSuppQuot");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSQuotNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSQuotNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RnDSuppQuot");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSQuotNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RnDSuppQuot");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                    FrmV.ShowDialog(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSQuotNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSQuotNo.Text != "")
                {
                    GrdSuppQuotEnq.Rows.Clear();
                    DataTable DT = new DataTable();
                    DT = BL.RnDSelectSupQuot("SelectHd", TxtSQuotNo.Text, "", "");
                    int row = DT.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSuppQuotEnq.Rows.Add();
                            GrdSuppQuotEnq.Rows[i].Cells[0].Value = DT.Rows[i]["QuotationNo"].ToString();
                            GrdSuppQuotEnq.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                            GrdSuppQuotEnq.Rows[i].Cells[2].Value = DT.Rows[i]["EnquiryNo"].ToString();
                            GrdSuppQuotEnq.Rows[i].Cells[3].Value = DT.Rows[i]["SupplierCode"].ToString();
                            GrdSuppQuotEnq.Rows[i].Cells[4].Value = DT.Rows[i]["SupplierName"].ToString();
                            GrdSuppQuotEnq.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                            GrdSuppQuotEnq.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSQuotNo.Clear();
                TxtFrom.Clear();
                TxtTo.Clear();
                FillGrid();
                TxtSQuotNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSuppQuotEnq_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSuppQuotEnq.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSuppQuotEnq.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("R & D", "Supplier Quotation");
                        //FrmRandDSupQuot_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdSuppQuotEnq.CurrentRow.Cells[5].Value);
                        TxtLocationName.Text = Convert.ToString(GrdSuppQuotEnq.CurrentRow.Cells[6].Value);
                        string sp = (Convert.ToString(GrdSuppQuotEnq.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtQuotNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdSuppQuotEnq.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdSuppQuotEnq.CurrentRow.Cells[0].Value));
                        SW.SWFormButtonStatus(this, "Update");
                        TblCtrlSuppQuot.SelectedTab = Add;
                        TxtQuotNo.Focus();
                    }
                    else if (GrdSuppQuotEnq.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("R & D", "Supplier Quotation");
                        //FrmRandDSupQuot_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.RnDSelectSupQuot("Delete", Convert.ToString(GrdSuppQuotEnq.CurrentRow.Cells[0].Value),"","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSQuotNo.Clear();
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                        }
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSuppQuotEnq_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSuppQuotEnq);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSuppQuotEnq_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSuppQuotEnq);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRandDSupQuot_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlSuppQuot_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlSuppQuot.SelectedTab.Text == "Edit")
                {
                    GrdSupQuot.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("R & D", "Supplier Quotation");
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdSupQuot.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtQuotRefDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtQuotDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {

                TxtEnqDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtEnqDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Quotation Date") == false)
                    {
                        TxtEnqDate.Clear();
                        TxtEnqDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtQuotRefDate.Text != "")
                {
                    if (SW.EntryDtChk("Quotation Referance Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtQuotRefDate.Text), "Quotation Date") == false)
                    {
                        TxtQuotRefDate.Clear();
                        TxtQuotRefDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnqNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSuppQuot");
                        FrmV.ShowDialog(this);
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(TxtLocationName, LblHelp, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = false;
                CodeGen();
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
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
                LblSDate.Visible = false;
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
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSQuotNo.Text == "")
                            {
                                DT = BL.SelectSupQuot("FromDt1", "", TxtFrom.Text, TxtTo.Text,"","",MdlAuto.StrUserName,"","");
                            }
                            else if (TxtSQuotNo.Text != "")
                            {
                                DT = BL.SelectSupQuot("FromDt2", "", TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrUserName, "", "");
                            }
                            GrdSuppQuotEnq.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GrdSuppQuotEnq.Rows.Add();
                                    GrdSuppQuotEnq.Rows[i].Cells[0].Value = DT.Rows[i]["QuotationNo"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                                    GrdSuppQuotEnq.Rows[i].Cells[2].Value = DT.Rows[i]["EnquiryNo"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[3].Value = DT.Rows[i]["SupplierCode"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[4].Value = DT.Rows[i]["SupplierName"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                                }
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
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
                LblSDate.Visible = false;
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSQuotNo.Text == "")
                            {
                                DT = BL.SelectSupQuot("FromDt1", "", TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrUserName, "", "");
                            }
                            else if (TxtSQuotNo.Text != "")
                            {
                                DT = BL.SelectSupQuot("FromDt2", "", TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrUserName, "", "");
                            }
                            GrdSuppQuotEnq.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GrdSuppQuotEnq.Rows.Add();
                                    GrdSuppQuotEnq.Rows[i].Cells[0].Value = DT.Rows[i]["QuotationNo"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                                    GrdSuppQuotEnq.Rows[i].Cells[2].Value = DT.Rows[i]["EnquiryNo"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[3].Value = DT.Rows[i]["SupplierCode"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[4].Value = DT.Rows[i]["SupplierName"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GrdSuppQuotEnq.Rows[i].Cells[6].Value = DT.Rows[i]["LocationName"].ToString();
                                }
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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
     
 
      
       
     

       

     
      

       
  

        
       
   