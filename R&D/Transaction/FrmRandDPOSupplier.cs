using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmRandDPOSupplier : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();        
        int Count = 0;
        String StrAction, ErrorResult, TmpInc;
        int _intIncNo;
        DataSet DS = new DataSet();
        SqlDataAdapter SDA = new SqlDataAdapter();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataRow DRow1 = null;
        public FrmRandDPOSupplier()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "" && CmbPOType.Text !="")
                {
                    TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtPoDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtPoDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_RnDPOSupplierHd", "Inc_No", "LocationCode", TxtLocationCode.Text, "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "POType", CmbPOType.Text);

                    TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    if (CmbPOType.Text == "DOMESTIC")
                    {
                        txtPoNo.Text = "PODM"+TmpInc;
                    }
                    else if (CmbPOType.Text == "ASSET")
                    {
                        txtPoNo.Text = "POAS" + TmpInc;
                    }
                    if (CmbPOType.Text == "IMPORT")
                    {
                        txtPoNo.Text = "POIM" + TmpInc;
                        txtCurrencyCode.Focus();
                    }
                    TxtIncPO.Text = TmpInc;
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                }
            }
            TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
        }



        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "" && CmbPOType.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtPoDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtPoDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_RnDPOSupplierHd", "Inc_No", "LocationCode", TxtLocationCode.Text, "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "POType", CmbPOType.Text);

                    TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    if (CmbPOType.Text == "DOMESTIC")
                    {
                        txtPoNo.Text = "PODM" + TmpInc;
                    }
                    else if (CmbPOType.Text == "ASSET")
                    {
                        txtPoNo.Text = "POAS" + TmpInc;
                    }
                    if (CmbPOType.Text == "IMPORT")
                    {
                        txtPoNo.Text = "POIM" + TmpInc;
                        txtCurrencyCode.Focus();
                    }
                    TxtIncPO.Text = TmpInc;
                }
            }
            TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
        }



        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertTable(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertTable(StrFlagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "POSupp":
                        SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_RnDPOSupplierHd A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.Accyear = '"+MdlAuto.StrAccYear+"' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        break;
                    case "Sup":
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd where Approval=1 ", "Sup", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PurInd":
                        SW.SWComSearch("select distinct Indent_No,Indent_Dt,Item_Code,B.ItemName,Qty from ViwIndPoPnd A,Tbl_ItemHd B where A.Item_Code = B.ItemCode", "PurInd", "Indent_No", "Indent_Dt", this, "", "Indent No", "Indent Date", "Desc", "Item_Code", "Item Code", "B.ItemName", "Item Name", "Qty", "Quantity","","","","", "", 0, "");
                        break;
                    case "InspBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "InspBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "AppBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "AppBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "VendorItemMap":
                        if (CmbPOType.Text == "DOMESTIC")
                        {
                            SW.SWComSearch("select DISTINCT ItemCode,ItemName,case when ChkConvUom=1 then ConvUom else UOM end as Uom ,Cost from Tbl_ItemHd where MainGroup<>'AS' and Approval=1", "VendorItemMap", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "UOM", "UOM", "Cost", "Rate", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbPOType.Text == "ASSET")
                        {
                            SW.SWComSearch("select DISTINCT ItemCode,ItemName,case when ChkConvUom=1 then ConvUom else UOM end as Uom ,Cost from Tbl_ItemHd where MainGroup='AS' and Approval=1 ", "VendorItemMap", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "UOM", "UOM", "Cost", "Rate", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbPOType.Text == "IMPORT")
                        {
                            SW.SWComSearch("select DISTINCT ItemCode,ItemName,case when ChkConvUom=1 then ConvUom else UOM end as Uom ,Cost from Tbl_ItemHd where Approval=1", "VendorItemMap", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "UOM", "UOM", "Cost", "Rate", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "CostCentre", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ExciseTax":
                        SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where LEFT(TaxCode,1)='P'", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ToLocation":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "ToLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;      
                    
                    case "SalesTax":
                        if (CmbSTType.Text == "CST")
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where LEFT(TaxCode,1)='P' and LEFT(Description,5)='C.S.T'", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbSTType.Text == "VAT")
                        {
                            SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where LEFT(TaxCode,1)='P' and LEFT(Description,3)='VAT'", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                            break;
                    case "Currency":
                            SW.SWComSearch("select distinct CurrencyCode,CurrencyName from Tbl_CurrencyMaster", "Currency", "CurrencyCode", "CurrencyName", this, "", "Currency Code", "Currency Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                    case "CommonItem":
                            if (!string.IsNullOrEmpty(GridPOSupplier.CurrentRow.Cells[2].Value.ToString()))
                            {
                                SW.SWComSearch("SELECT DISTINCT ItemCode,ItemName FROM Tbl_ItemHd", "CommonItem", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPurSupplier_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GridPOSupplier);
                SW.SWRowHeaderNo(GridPOSupplier);
                SW.SWGridColor(GridSupplierPO);
                SW.SWRowHeaderNo(GridSupplierPO);
                SW.SWGridColor(GrdSchedule);
                SW.SWRowHeaderNo(GrdSchedule);
                SW.SetFunctionalrights("R & D", "Purchase Order");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtLocationCode.Focus();
                ChkWithSchedule.Enabled = true;
                PnlSchedule.Visible = false;

                CodeGen();
                DtData1.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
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

        private void TxtboxClear()
        {
            TxtCessPer.Clear();
            TxtCessAmt.Clear();
            txtEdAmount.Clear();
            txtEdPer.Clear();
            TxtGrandTotal.Clear();
            TxtNetTotal.Clear();
            TxtOtherCharges.Clear();
            TxtPackFwdAmt.Clear();
            TxtPackFwdPer.Clear();
            TxtRoundAmt.Clear();
            TxtShCessAmt.Clear();
            TxtShCessPer.Clear();
            TxtSTAmt.Clear();
            TxtSTPer.Clear();
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPoNo.Text +"/" + TxtAccYr.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CommonItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Model", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("OrdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("POClose", typeof(string)));
            DtData.Columns.Add(new DataColumn("POCloseDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
       

            for (int i = 0; i < GridPOSupplier.RowCount - 1; i++)
            {
                String sPoClose = Convert.ToString(GridPOSupplier.Rows[i].Cells[10].Value);
                String chkPoclose;
                if (sPoClose == "True")
                {
                    chkPoclose = "1";
                }
                else
                {
                    chkPoclose = "0";
                }
                DRow = DtData.NewRow();
                DRow["PoNo"] = Convert.ToString(com);
                DRow["PurIndNo"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[0].Value);
                if (Convert.ToString(GridPOSupplier.Rows[i].Cells[1].Value) != "")
                {
                    DRow["PurIndDate"] = (Convert.ToDateTime(GridPOSupplier.Rows[i].Cells[1].Value.ToString()).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["PurIndDate"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[1].Value);
                }
                DRow["ItemCode"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[2].Value);
                DRow["CommonItemCode"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[4].Value);
                DRow["Model"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[6].Value);
                DRow["ReqQty"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[7].Value);
                DRow["OrdQty"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[8].Value);
                DRow["UOM"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[9].Value);
                DRow["Rate"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[10].Value);
                DRow["Amount"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[11].Value);
                DRow["AccessibleRate"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[12].Value);
                DRow["AccessibleAmount"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[13].Value);
                DRow["POClose"] = Convert.ToString(chkPoclose);
                if (Convert.ToString(GridPOSupplier.Rows[i].Cells[15].Value) != "")
                {
                    DRow["POCloseDate"] = (Convert.ToString(GridPOSupplier.Rows[i].Cells[15].Value).ToString()).Substring(0, 10);
                }
                else
                {
                    DRow["POCloseDate"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[15].Value);
                }
                DRow["Purpose"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[16].Value);
                DRow["Remarks"] = Convert.ToString(GridPOSupplier.Rows[i].Cells[17].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String sChkOpenFlag;
            if (ChkOpenPo.Checked == true)
            {
                sChkOpenFlag = "1";
            }
            else
            {
                sChkOpenFlag = "0";
            }
            String sChkCloseFlag;
            if (ChkPOClose.Checked == true)
            {
                sChkCloseFlag = "1";
            }
            else
            {
                sChkCloseFlag = "0";
            }
            String RoundAmtWords = "";
            if (TxtRoundAmt.Text != "0.00")
            {
                RoundAmtWords = SW.SWAmtToWord(TxtRoundAmt.Text);
            }

            DtAllocatesch = DtData1;
            DtInsert = BL.RnDPOSupplierHd(com.ToString(), TxtAccYr.Text, TxtPoDate.Text, txtSuppCode.Text, TxtSuppName.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, TxtOurRefNo.Text, TxtOurRefDt.Text,
            sChkOpenFlag, sChkCloseFlag, TxtValidupto.Text, TxtPackFwdPer.Text, TxtPackFwdAmt.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text,
            TxtSTPer.Text, TxtSTAmt.Text, CmbSTType.Text, TxtOtherCharges.Text, TxtPaymentTerms.Text, CmbModeOfDis.Text,TxtDelivery.Text, TxtFreight.Text, TxtInsurance.Text, TxtGrandTotal.Text, TxtNetTotal.Text,
            TxtRoundAmt.Text, TxtRemarks.Text, TxtIncPO.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, RoundAmtWords.ToString(),
            TxtInspBy.Text, TxtAppBy.Text, TxtLocationCode.Text, DtAllocatesch, txtExcisetaxCode.Text, txtSaleTaxCode.Text, CmbFreight.Text, txtDeliveryCode.Text,CmbPOType.Text,txtCurrencyCode.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
               // MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                MessageBox.Show("PO No" + " " + Convert.ToString(txtPoNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            
                GridPOSupplier.Rows.Clear();
                GrdSchedule.Rows.Clear();
                DtData1.Rows.Clear();
                CmbFreight.SelectedIndex = -1;
                CmbModeOfDis.SelectedIndex = -1;
                CmbPOType.SelectedIndex = -1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("R & D", "Purchase Order");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");               
                TxtLocationCode.Focus();
                PnlSchedule.Visible = false;
                FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                ChkWithSchedule.Enabled = true;
                CmbPOType.Enabled = true;            
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "POSupp":
                        TxtSPoNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        txtDeliveryCode.Text = FrmView.listvar;
                        TxtDelivery.Text = FrmView.ListSubVar;

                        CmbPOType.Focus();
                        break;
                    case "ToLocation":
                        txtDeliveryCode.Text = FrmView.listvar;
                        TxtDelivery.Text = FrmView.ListSubVar;
                        break;

                    case "Currency":
                        txtCurrencyCode.Text = FrmView.listvar;
                        txtCurrencyName.Text = FrmView.ListSubVar;
                        break;


                    case "Sup":
                        txtSuppCode.Text = FrmView.listvar;
                        TxtSuppName.Text = FrmView.ListSubVar;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        //DataSet DS = new DataSet();
                        //SqlDataAdapter SDA = new SqlDataAdapter();
                        //SDA = new SqlDataAdapter("Select CreditDay,Ed,Cess,ShCess,TaxType,Tax from Tbl_SupplierHd where SuppCode='" + FrmView.listvar + "'", con);
                        //SDA.Fill(DS, "Tbl_SupplierHd");
                        //int row = DS.Tables[0].Rows.Count-1;
                        //if (DS.Tables[0].Rows.Count > 0)
                        //{
                        //    TxtPaymentTerms.Text = DS.Tables[0].Rows[row].ItemArray[0].ToString();
                        //    txtEdPer.Text = DS.Tables[0].Rows[row].ItemArray[1].ToString();
                        //    TxtCessPer.Text = DS.Tables[0].Rows[row].ItemArray[2].ToString();
                        //    TxtShCessPer.Text = DS.Tables[0].Rows[row].ItemArray[3].ToString();
                        //    CmbTaxType.Text = DS.Tables[0].Rows[row].ItemArray[4].ToString();
                        //    TxtSTPer.Text = DS.Tables[0].Rows[row].ItemArray[5].ToString();
                        //}                        
                        TxtSupRefNo.Focus();
                        break;

                    case "PurInd":
                        int RowCount = GridPOSupplier.RowCount;
                        if ((GridPOSupplier.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GridPOSupplier, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                RowCount = GridPOSupplier.RowCount;
                                GridPOSupplier.Rows.Add();
                                GridPOSupplier.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridPOSupplier.Rows[RowCount - 1].Cells[1].Value = (Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy"));
                                GridPOSupplier.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GridPOSupplier.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GridPOSupplier.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GridPOSupplier.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                GridPOSupplier.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar3;
                                GridPOSupplier.Rows[RowCount - 1].Cells[9].Value = SW.SWGet_Name("UOM", "Tbl_PurIndentDt", "Item_Code", FrmView.ListSubVar1);
                                GridPOSupplier.Rows[RowCount - 1].Cells[8].Selected = true;
                                GridPOSupplier.CurrentCell = GridPOSupplier.Rows[RowCount - 1].Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("This Purchase Indent No Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridPOSupplier, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                GridPOSupplier.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridPOSupplier.CurrentRow.Cells[1].Value = (Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy"));
                                GridPOSupplier.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GridPOSupplier.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                                GridPOSupplier.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GridPOSupplier.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                GridPOSupplier.CurrentRow.Cells[7].Value = FrmView.ListSubVar3;
                                GridPOSupplier.CurrentRow.Cells[9].Value = SW.SWGet_Name("UOM", "Tbl_PurIndentDt", "Item_Code", FrmView.ListSubVar1);
                                GridPOSupplier.CurrentRow.Cells[8].Selected = true;
                                GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("This Purchase Indent No Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "VendorItemMap":
                        RowCount = GridPOSupplier.RowCount;
                        if ((GridPOSupplier.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GridPOSupplier, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                            {
                                RowCount = GridPOSupplier.RowCount;
                                GridPOSupplier.Rows.Add();
                                GridPOSupplier.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GridPOSupplier.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                                GridPOSupplier.Rows[RowCount - 1].Cells[4].Value = FrmView.listvar;
                                GridPOSupplier.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar;
                                GridPOSupplier.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar1;
                                GridPOSupplier.Rows[RowCount - 1].Cells[10].Value = FrmView.ListSubVar2;
                                GridPOSupplier.Rows[RowCount - 1].Cells[8].Selected = true;
                                GridPOSupplier.CurrentCell = GridPOSupplier.Rows[RowCount - 1].Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridPOSupplier, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                            {
                                GridPOSupplier.CurrentRow.Cells[2].Value = FrmView.listvar;
                                GridPOSupplier.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                                GridPOSupplier.CurrentRow.Cells[4].Value = FrmView.listvar;
                                GridPOSupplier.CurrentRow.Cells[5].Value = FrmView.ListSubVar;
                                GridPOSupplier.CurrentRow.Cells[9].Value = FrmView.ListSubVar1;
                                GridPOSupplier.CurrentRow.Cells[10].Value = FrmView.ListSubVar2;
                                GridPOSupplier.CurrentRow.Cells[8].Selected = true;
                                GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "CommonItem":                        
                        GridPOSupplier.CurrentRow.Cells[4].Value = FrmView.listvar;
                        GridPOSupplier.CurrentRow.Cells[5].Value = FrmView.ListSubVar;
                        break;

                    case "InspBy":
                        TxtInspBy.Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;

                    case "AppBy":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        break;

                    case "SalesTax":
                        txtSaleTaxCode.Text = FrmView.listvar;
                        txtSaleTaxName.Text = FrmView.ListSubVar;

                        DataTable dt = BL.SelectExpenseJournal(txtSaleTaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["SPercentage1"].ToString() != "")
                            {
                                TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                                txtLedgeCodeSaleTax.Text = dt.Rows[0]["AccCode1"].ToString();
                                txtLedgeNameSaleTax.Text = dt.Rows[0]["SDescription1"].ToString();
                            }
                            CalculateNetTotal();
                        }
                        break;

                    case"ExciseTax":
                    txtExcisetaxCode.Text=FrmView.listvar;
                    txtExciseTaxName.Text=FrmView.ListSubVar;
                    dt = BL.SelectExpenseJournal(txtExcisetaxCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtEdPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeExcise.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameExcise.Text = dt.Rows[0]["SDescription1"].ToString();

                        }
                        if (dt.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            TxtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtLedgeCodeCess.Text = dt.Rows[0]["AccCode2"].ToString();
                            txtLedgeNameCess.Text = dt.Rows[0]["SDescription2"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            TxtShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtLedgeCodeShCess.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtLedgeNameShCess.Text = dt.Rows[0]["SDescription3"].ToString();
                        }
                        CalculateNetTotal();
                    }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(string PoNo)
        {
            try
            {
                DataTable dt = new DataTable();
                string po=Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value);

                dt = BL.RnDPOSupplierSelect("SelectHd", po, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtIncPO.Text = dt.Rows[0]["Inc_No"].ToString();
                    if (Convert.ToString(dt.Rows[0]["PoDate"]) == "")
                    {
                        TxtPoDate.Text = "";
                    }
                    else
                    {
                        TxtPoDate.Text = (Convert.ToDateTime(dt.Rows[0]["PoDate"]).ToString("dd/MM/yyyy"));
                    }
                    txtSuppCode.Text = dt.Rows[0]["SupCode"].ToString();
                    TxtSupRefNo.Text = dt.Rows[0]["SupRefCode"].ToString();
                    if (Convert.ToString(dt.Rows[0]["SupRefDate"]) == "")
                    {
                        TxtSupRefDt.Text = "";
                    }
                    else
                    {
                        TxtSupRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["SupRefDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtOurRefNo.Text = dt.Rows[0]["OurRefCode"].ToString();
                    if (Convert.ToString(dt.Rows[0]["OurRefDate"]) == "")
                    {
                        TxtOurRefDt.Text = "";
                    }
                    else
                    {
                        TxtOurRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["OurRefDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[0]["ChkOpen"].ToString()) == "1")
                    {
                        ChkOpenPo.Checked = true;
                    }
                    else
                    {
                        ChkOpenPo.Checked = false;
                    }
                    if (Convert.ToString(dt.Rows[0]["ChkClose"].ToString()) == "1")
                    {
                        ChkPOClose.Checked = true;
                    }
                    else
                    {
                        ChkPOClose.Checked = false;
                    }
                    if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                    {
                        TxtValidupto.Text = "";
                    }
                    else
                    {
                        TxtValidupto.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                    }
                    TxtPackFwdPer.Text = dt.Rows[0]["PackFwdPer"].ToString();
                    TxtPackFwdAmt.Text = dt.Rows[0]["PackFwdAmt"].ToString();
                    txtEdPer.Text = dt.Rows[0]["EDPer"].ToString();
                    txtEdAmount.Text = dt.Rows[0]["EDAmt"].ToString();
                    TxtCessPer.Text = dt.Rows[0]["CessPer"].ToString();
                    TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                    TxtShCessPer.Text = dt.Rows[0]["SHCessPer"].ToString();
                    TxtShCessAmt.Text = dt.Rows[0]["SHCessAmt"].ToString();
                    TxtSTPer.Text = dt.Rows[0]["TaxPer"].ToString();
                    TxtSTAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                    CmbSTType.Text = dt.Rows[0]["TaxType"].ToString();
                    TxtOtherCharges.Text = dt.Rows[0]["Charges"].ToString();
                    TxtPaymentTerms.Text = dt.Rows[0]["PayTerm"].ToString();
                    CmbModeOfDis.Text = dt.Rows[0]["Despatch"].ToString();
                    txtDeliveryCode.Text = dt.Rows[0]["DeliveryCode"].ToString();
                    TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                    TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                    TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                    TxtGrandTotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                    TxtNetTotal.Text = dt.Rows[0]["NetAmt"].ToString();
                    TxtRoundAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                    TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    TxtInspBy.Text = dt.Rows[0]["InspBy"].ToString();
                    TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                    txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                    txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                    txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                    txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                    CmbFreight.Text = dt.Rows[0]["FrieghtType"].ToString();
                    ChkWithSchedule.Enabled = false;
                    CmbPOType.Text = dt.Rows[0]["POType"].ToString();
                    CmbPOType.Enabled = false;
                    txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                    txtCurrencyName.Text = SW.SWGet_Name("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", txtCurrencyCode.Text);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string PoNo)
        {
            try
            {
                GridPOSupplier.Rows.Clear();
                string po=Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value);
                DataTable dt = BL.RnDPOSupplierSelect("SelectDt", po,"","","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <dt.Rows.Count; i++)
                    {
                        GridPOSupplier.Rows.Add();
                        GridPOSupplier.Rows[i].Cells[0].Value = dt.Rows[i]["PurIndNo"].ToString();
                        if (Convert.ToString(dt.Rows[i]["PurIndDate"]) == "")
                        {
                            GridPOSupplier.Rows[i].Cells[1].Value = "";
                        }
                        else
                        {
                            GridPOSupplier.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["PurIndDate"]).ToString("dd/MM/yyyy");
                        }
                        GridPOSupplier.Rows[i].Cells[2].Value = dt.Rows[i]["ItemCode"].ToString();
                        GridPOSupplier.Rows[i].Cells[3].Value = dt.Rows[i]["ItemName"].ToString();
                        GridPOSupplier.Rows[i].Cells[4].Value = dt.Rows[i]["CommonItemCode"].ToString();
                        if (!string.IsNullOrEmpty(dt.Rows[i]["CommonItemCode"].ToString()))
                        {
                            GridPOSupplier.Rows[i].Cells[5].Value = "";
                        }
                        else
                        {
                            GridPOSupplier.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["CommonItemCode"].ToString());
                        }
                        GridPOSupplier.Rows[i].Cells[6].Value =dt.Rows[i]["Model"].ToString();
                        GridPOSupplier.Rows[i].Cells[7].Value =dt.Rows[i]["ReqQty"].ToString();
                        GridPOSupplier.Rows[i].Cells[8].Value =dt.Rows[i]["OrdQty"].ToString();
                        GridPOSupplier.Rows[i].Cells[9].Value =dt.Rows[i]["UOM"].ToString();
                        GridPOSupplier.Rows[i].Cells[10].Value =dt.Rows[i]["Rate"].ToString();
                        GridPOSupplier.Rows[i].Cells[11].Value =dt.Rows[i]["Amount"].ToString();
                        GridPOSupplier.Rows[i].Cells[12].Value = dt.Rows[i]["AccessibleRate"].ToString();
                        GridPOSupplier.Rows[i].Cells[13].Value = dt.Rows[i]["AccessibleAmount"].ToString();

                        if (Convert.ToString(dt.Rows[i]["POClose"]) == "1")
                        {
                            GridPOSupplier.Rows[i].Cells[14].Value = true;
                        }
                        else
                        {
                            GridPOSupplier.Rows[i].Cells[14].Value = false;
                        }
                        if (dt.Rows[i]["POCloseDate"].ToString() == "")
                        {
                            GridPOSupplier.Rows[i].Cells[15].Value = "";
                        }
                        else
                        {

                            GridPOSupplier.Rows[i].Cells[15].Value = Convert.ToDateTime(dt.Rows[i]["POCloseDate"]).ToString("dd/MM/yyyy");
                        }
                        GridPOSupplier.Rows[i].Cells[16].Value =dt.Rows[i]["Purpose"].ToString();
                        GridPOSupplier.Rows[i].Cells[17].Value =dt.Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayScheduleTable(string PoNo)
        {
            try
            {

                DtData1 = BL.RnDPOSupplierSelect("SupSchedule", PoNo, "", "", "");
                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Sup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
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

        private void txtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridPOSupplier_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridPOSupplier, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridPOSupplier.CurrentCell.ColumnIndex == 0)
                    {
                        //if (ChkOpenPo.Checked == false)
                        {
                            Callsearch("PurInd");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                            FrmV.Show(this);
                        }
                    }
                    else if (GridPOSupplier.CurrentCell.ColumnIndex == 2)
                    {
                        //if (ChkOpenPo.Checked == false)
                        {
                            Callsearch("VendorItemMap");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                            FrmV.Show(this);
                        }
                    }
                    else if (GridPOSupplier.CurrentCell.ColumnIndex == 5)
                    {
                        //if (ChkOpenPo.Checked == false)
                        {
                            Callsearch("CommonItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridPOSupplier);
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 7 || GridPOSupplier.CurrentCell.ColumnIndex == 6 || GridPOSupplier.CurrentCell.ColumnIndex == 8 || GridPOSupplier.CurrentCell.ColumnIndex == 9)
                {
                    ChkOrdQty();
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridPOSupplier.Rows.Insert(GridPOSupplier.CurrentRow.Index, DataGrid);
                }
                if ((GridPOSupplier.CurrentCell.ColumnIndex == 9) && e.KeyCode == Keys.Enter)
                {
                    if (Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value) != "" && Convert.ToString(GridPOSupplier.CurrentRow.Cells[3].Value) != "" &&  Convert.ToString(GridPOSupplier.CurrentRow.Cells[8].Value) != "" && Convert.ToDouble(GridPOSupplier.CurrentRow.Cells[8].Value) > 0)
                    {
                        PnlSchedule.Visible = true;
                        PnlSchedule.BringToFront();
                        GrdSchedule.Focus();
                        TxtItemcode.Text = (GridPOSupplier.CurrentRow.Cells[2].Value).ToString();
                        TxtItemName.Text = (GridPOSupplier.CurrentRow.Cells[3].Value).ToString();
                        TxtOrderQty.Text = (GridPOSupplier.CurrentRow.Cells[8].Value).ToString();

                        GrdSchedule.Rows.Clear();

                        if (DtData1.Rows.Count >= 1)
                        {
                            GrdSchedule.Rows.Clear();
                            int intCount = DtData1.Rows.Count;
                            int intRow;
                            intRow = 0;
                            if (intCount > 0)
                            {
                                string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                                for (int i = 0; i <= intCount - 1; i++)
                                {
                                    if ((DtData1.Rows[i]["PurIndNo"].ToString() == GridPOSupplier.CurrentRow.Cells[0].Value.ToString()) && (DtData1.Rows[i]["ItemCode"].ToString() == GridPOSupplier.CurrentRow.Cells[2].Value.ToString()) && (DtData1.Rows[i]["PoNo"].ToString() == com))
                                    {
                                        GrdSchedule.Rows.Add();
                                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                                        intRow++;
                                    }
                                }
                                ScheduleCalc();
                            }
                        }
                    }
                }
                SW.SWRowHeaderNo(GridPOSupplier);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Digit()
        {
            if (txtEdPer.Text == "") txtEdPer.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (TxtCessPer.Text == "") TxtCessPer.Text = "0.00";
            if (TxtShCessPer.Text == "") TxtShCessPer.Text = "0.00";
            if (TxtSTPer.Text == "") TxtSTPer.Text = "0.00";
            if (TxtPackFwdPer.Text == "") TxtPackFwdPer.Text = "0.00";
            if (txtEdAmount.Text == "") txtEdAmount.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (TxtShCessAmt.Text == "") TxtShCessAmt.Text = "0.00";
            if (TxtSTAmt.Text == "") TxtSTAmt.Text = "0.00";
            if (TxtOtherCharges.Text == "") TxtOtherCharges.Text = "0.00";
            if (TxtPackFwdAmt.Text == "") TxtPackFwdAmt.Text = "0.00";
            if (TxtGrandTotal.Text == "") TxtGrandTotal.Text = "0.00";
            if (TxtNetTotal.Text == "") TxtNetTotal.Text = "0.00";
            if (TxtRoundAmt.Text == "") TxtRoundAmt.Text = "0.00";
        }

        private void GridPOSupplier_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridPOSupplier.CurrentCell.ColumnIndex == 11)
                {
                    if (StrAction == "Save")
                    {
                        GridPOSupplier.CurrentRow.Cells[12].Value = (GridPOSupplier.CurrentRow.Cells[10].Value).ToString();
                        SubTotal();
                        GridPOSupplier.CurrentRow.Cells[13].Value = (GridPOSupplier.CurrentRow.Cells[11].Value).ToString();
                    }
                    ChkOrdQty();
                    SubTotal();
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 12 || GridPOSupplier.CurrentCell.ColumnIndex == 13)
                {
                    ChkOrdQty();
                    SubTotal();
                }
                lblhelp1.Visible = false;
                lblhelp2.Visible = false;
                lblRowIns.Visible = false;
                lblrowDelete.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridPOSupplier_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridPOSupplier.CurrentCell.ColumnIndex == 7)
                {
                    if (StrAction == "Save")
                    {
                        GridPOSupplier.CurrentRow.Cells[12].Value = (GridPOSupplier.CurrentRow.Cells[10].Value).ToString();
                        SubTotal();
                        GridPOSupplier.CurrentRow.Cells[13].Value = (GridPOSupplier.CurrentRow.Cells[11].Value).ToString();
                    }
                    ChkOrdQty();
                    SubTotal();
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 12 || GridPOSupplier.CurrentCell.ColumnIndex == 13)
                {
                    ChkOrdQty();
                    SubTotal();
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 0)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        lblhelp1.Visible = true;
                    }
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 5 && Convert.ToString(GridPOSupplier.CurrentRow.Cells[5].Value) == "")
                {
                    lblhelp1.Visible = true;
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 0 && Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value) == "")
                {
                    lblhelp1.Visible = true;
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 2 && Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value) == "")
                {
                    lblhelp1.Visible = true;
                }
                lblRowIns.Visible = true;
                if (GridPOSupplier.RowCount > 1)
                {
                    lblrowDelete.Visible = true;
                }
                else
                {
                    lblrowDelete.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkOrdQty()
        {
            //Double IndQty, OrdQty;
            //for (int i = 0; i < GridPOSupplier.RowCount - 1; i++)
            //{
            //    IndQty = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[9].Value);
            //    OrdQty = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[10].Value);
            //    if (OrdQty > IndQty)
            //    {
            //        MessageBox.Show("Order Qty should not be greater than Required Qty");
            //        GridPOSupplier.Rows[i].Cells[10].Value = 0;
            //    }
            //}
        }

        private void CalculateNetTotal()
        {
            Digit();
            if (Convert.ToDouble(TxtGrandTotal.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                //if (TxtPackFwdPer.Text != "0.00")
                //{
                //    Double PFPer = Convert.ToDouble(TxtPackFwdPer.Text);
                //    Double PFAmt = PFPer * ((Convert.ToDouble(TxtGrandTotal.Text)) / 100);
                //    TxtPackFwdAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                //}
                if (txtEdPer.Text != "0.00")
                {
                    Double Edper = Convert.ToDouble(txtEdPer.Text);
                    Double Ed = Edper * ((Convert.ToDouble(TxtAccessTot.Text) + Convert.ToDouble(TxtPackFwdAmt.Text)) / 100);
                    txtEdAmount.Text = STCOM.STRndFormatNo(Ed, 2).ToString();
                }
                if (TxtCessPer.Text != "0.00")
                {
                    float Cessper = float.Parse(TxtCessPer.Text);
                    Double CessAmt = Cessper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                }
                if (TxtShCessPer.Text != "0.00")
                {
                    float SHper = float.Parse(TxtShCessPer.Text);
                    Double ShAmt = SHper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                    TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                }
                if (TxtSTPer.Text != "0.00")
                {
                    float TaxPer = float.Parse(TxtSTPer.Text);
                    Double TaxAmt = TaxPer * ((Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text)) / 100);
                    TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                }
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtOtherCharges.Text));
                TxtNetTotal.Text = NetAmt.ToString();
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            }
            else
            {
                TxtCessAmt.Text = "0.00";
                TxtShCessAmt.Text = "0.00";
                txtEdAmount.Text = "0.00";
                TxtPackFwdAmt.Text = "0.00";
                TxtSTAmt.Text = "0.00";
                TxtOtherCharges.Text = "0.00";
                TxtGrandTotal.Text = "0.00";
                TxtNetTotal.Text = "0.00";
                TxtRoundAmt.Text = "0.00";
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSupRefDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtPoDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackFwdPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtPackFwdPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPackFwdPer.Text)))
                    {
                        TxtPackFwdPer.Text = "";
                        TxtPackFwdPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtPackFwdPer.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtEdPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(txtEdPer.Text)))
                    {
                        txtEdPer.Text = "";
                        txtEdPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(txtEdPer.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtCessPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer.Text)))
                    {
                        TxtCessPer.Text = "";
                        TxtCessPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtCessPer.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtShCessPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtShCessPer.Text)))
                    {
                        TxtShCessPer.Text = "";
                        TxtShCessPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtShCessPer.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSTPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSTPer.Text)))
                    {
                        TxtSTPer.Text = "";
                        TxtSTPer.Focus();
                    }
                }
                CalculateNetTotal();
                SW.SWNumeric(Convert.ToString(TxtSTPer.Text), e);
            }
            catch (Exception ex)
            {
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackFwdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtOurRefDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtValidupto.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRandDPOSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackFwdPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPackFwdPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPackFwdPer.Text)))
                    {
                        TxtPackFwdPer.Text = "";
                        TxtPackFwdPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtEdPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(txtEdPer.Text)))
                    {
                        txtEdPer.Text = "";
                        txtEdPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCessPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer.Text)))
                    {
                        TxtCessPer.Text = "";
                        TxtCessPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtShCessPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtShCessPer.Text)))
                    {
                        TxtShCessPer.Text = "";
                        TxtShCessPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSTPer.Text)))
                    {
                        TxtSTPer.Text = "";
                        TxtSTPer.Text = "";
                        TxtSTPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOtherCharges_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSuppCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblHelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSuppCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls3, lblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP1, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtPoDate.Text.Length < 10)
                {
                    SW.IsDate(TxtPoDate.Text);
                    TxtPoDate.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupRefDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupRefDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtSupRefDt.Text != "")
                {
                    if (TxtSupRefDt.TextLength < 10)
                    {
                        SW.IsDate(TxtSupRefDt.Text);
                        TxtSupRefDt.Clear();
                        TxtSupRefDt.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                        {
                            TxtSupRefDt.Text = "";
                            TxtSupRefDt.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOurRefDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP3, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOurRefDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtOurRefDt.Text != "")
                {
                    if (TxtOurRefDt.TextLength < 10)
                    {
                        SW.IsDate(TxtOurRefDt.Text);
                        TxtOurRefDt.Clear();
                        TxtOurRefDt.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                        {
                            TxtOurRefDt.Text = "";
                            TxtOurRefDt.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidupto_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP4, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidupto_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtValidupto.Text != "")
                {
                    if (TxtValidupto.TextLength < 10)
                    {
                        SW.IsDate(TxtValidupto.Text);
                        TxtValidupto.Clear();
                        TxtValidupto.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                        {
                            TxtValidupto.Text = "";
                            TxtValidupto.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupRefDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtSupRefDt);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOurRefDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtOurRefDt);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidupto_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtValidupto);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Calculate()
        {
            TxtPackFwdPer.Text = "0";
            TxtPackFwdAmt.Text = "0";
            txtEdPer.Text = "0";
            txtEdAmount.Text = "0";
            TxtCessPer.Text = "0";
            TxtCessAmt.Text = "0";
            TxtShCessPer.Text = "0";
            TxtShCessAmt.Text = "0";
            TxtSTPer.Text = "0";
            TxtSTAmt.Text = "0";
            TxtOtherCharges.Text = "0";
            TxtGrandTotal.Text = "0";
            TxtNetTotal.Text = "0";
            TxtRoundAmt.Text = "0";
        }

        private void GridPOSupplier_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridPOSupplier.CurrentCell.ColumnIndex == 5)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("CommonItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 2)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 0)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("PurInd");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkOpenPo_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkOpenPo.Checked == true)
                {
                    for (int i = 0; i < GridPOSupplier.RowCount; i++)
                    {
                        GridPOSupplier.Rows[i].Cells[10].Value = "0.00";
                        GridPOSupplier.Rows[i].Cells[10].ReadOnly = true;
                    }
                    SubTotal();
                    ChkWithSchedule.Checked = true;
                }
                else
                {
                    for (int i = 0; i < GridPOSupplier.RowCount; i++)
                    {
                        GridPOSupplier.Rows[i].Cells[10].ReadOnly = false;
                    }
                    SubTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubTotal()
        {
            Double _Qty, _Rate, _Amount, TotalAmt, _accessibleAmt, _accessibleRate, AccessTotalAmt;
            _Amount = 0; TotalAmt = 0; AccessTotalAmt = 0;

            for (int i = 0; i < GridPOSupplier.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[8].Value);
                _Rate = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[10].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                _accessibleRate = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[12].Value);
                _accessibleAmt = Convert.ToDouble(_Qty * _accessibleRate);
                GridPOSupplier.Rows[i].Cells[11].Value = Convert.ToDouble(_Amount);
                GridPOSupplier.Rows[i].Cells[13].Value = Convert.ToDouble(_accessibleAmt);
                TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                AccessTotalAmt = AccessTotalAmt + Convert.ToDouble(_accessibleAmt);
            }
            TxtAccessTot.Text = (AccessTotalAmt.ToString());
            TxtGrandTotal.Text = (TotalAmt.ToString());
            CalculateNetTotal();
        }

        private void CmbTaxType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackFwdAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdAmount_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTAmt_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrandTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNetTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRoundAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupRefNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("SupRefCode", "Tbl_RnDPOSupplierHd", "SupCode", txtSuppCode.Text, "Accyear", TxtAccYr.Text, "SupRefCode", TxtSupRefNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Reference No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtSupRefNo.Clear();
                            TxtSupRefNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSupRefDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                    {
                        TxtSupRefDt.Text = "";
                        TxtSupRefDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtOurRefDt.Text != "")
                {
                    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                    {
                        TxtOurRefDt.Text = "";
                        TxtOurRefDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtValidupto.Text != "")
                {
                    if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                    {
                        TxtValidupto.Text = "";
                        TxtValidupto.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPackFwdAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
               // e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEdAmount_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbTaxType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrandTotal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNetTotal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRoundAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtFreight.Text, e);
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreight_Validating(object sender, CancelEventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridPOSupplier_Validated(object sender, EventArgs e)
        {
            try
            {
                SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridPOSupplier_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridPOSupplier);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AutoValue()
        {
            txtEdPer.Text = "12";
            TxtCessPer.Text = "2";
            TxtShCessPer.Text = "1";
        }

        private void FrmRandDPOSupplier_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Purchase Order");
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

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InspBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            try
            {
                //LblHelpName.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelpName.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelpName.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelpName.Visible = false;
            }
            catch (Exception ex)
            {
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
                if (txtSuppCode.Text == "")
                {
                    MessageBox.Show("Supplier Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtSuppCode.Focus();
                }
                else
                {
                    if (SW.SWGridValidate(GridPOSupplier))
                    {
                        if (SW.SWGridValidate(GrdSchedule))
                        {
                            for (int i = 0; i < GridPOSupplier.RowCount - 1; i++)
                            {
                                Count = 0;
                                for (int j = 0; j < GridPOSupplier.ColumnCount; j++)
                                {
                                    if (Convert.ToString(GridPOSupplier.Rows[i].Cells[j].Value) == "" || Convert.ToString(GridPOSupplier.Rows[i].Cells[j].Value) == "" || Convert.ToString(GridPOSupplier.Rows[i].Cells[j].Value) == "" || Convert.ToString(GridPOSupplier.Rows[i].Cells[j].Value) == "")
                                    {
                                        Count++;
                                        if (GridPOSupplier.ColumnCount == Count)
                                        {
                                            MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                            GridPOSupplier.Focus();
                                            GridPOSupplier.Rows[i].Cells[0].Selected = true;
                                            GridPOSupplier.CurrentCell = GridPOSupplier.Rows[i].Cells[0];
                                            return;
                                        }
                                    }
                                }
                            }
                            if (SW.ValidateForm(this))
                            {
                                if (StrAction == "Save")
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }
                                else if (StrAction == "Update")
                                {
                                    //if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value), "", "", "Supplier GRN"))
                                    {
                                        //if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value), "", "", "Purchase Order Amendment"))
                                        {
                                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                ChangeRecord(StrAction);
                                            }
                                        }
                                    }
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Purchase Order");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GridPOSupplier.Rows.Clear();
                    GrdSchedule.Rows.Clear();
                    DtData1.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    CmbFreight.SelectedIndex = -1;
                    CmbModeOfDis.SelectedIndex = -1;
                    CmbPOType.SelectedIndex = -1;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    ChkWithSchedule.Enabled = true;
                    PnlSchedule.Visible = false;
                    CmbPOType.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSPoNo.Clear();
                TxtFrom.Clear();
                TxtTo.Clear();
                FillGrid();
                TxtSPoNo.Focus();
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
            GridSupplierPO.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.RnDPOSupplierSelect("FillGrid", "", "", "", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridSupplierPO.Rows.Add();
                    GridSupplierPO.Rows[i].Cells[0].Value = dt.Rows[i]["PoNo"].ToString();
                    GridSupplierPO.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GridSupplierPO.Rows[i].Cells[2].Value = dt.Rows[i]["SupCode"].ToString();
                    GridSupplierPO.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
                    GridSupplierPO.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
                    GridSupplierPO.Rows[i].Cells[5].Value = dt.Rows[i]["LocationName"].ToString();
                }
            }                       
        }

        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("POSupp");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblPOF1Help.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblPOF1Help.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSupplierPO_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value) != "")
                {
                    if (GridSupplierPO.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("R & D", "Purchase Order");
                        //FrmRandDPOSupplier_Activated("",e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GridSupplierPO.CurrentRow.Cells[4].Value);
                        TxtLocationName.Text = Convert.ToString(GridSupplierPO.CurrentRow.Cells[5].Value);
                        string sp = (Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYr.Text = sps[1];
                        txtSuppCode.Text = Convert.ToString(GridSupplierPO.CurrentRow.Cells[2].Value);
                        TxtSuppName.Text = Convert.ToString(GridSupplierPO.CurrentRow.Cells[3].Value);
                        DisplayHeaderTable(Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value));
                       
                        DisplayScheduleTable(Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value));
                        
                        TbCtrlSuppPo.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        ChkWithSchedule.Enabled = true;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GridSupplierPO.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("R & D", "Purchase Order");
                        //if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value), "", "", "Supplier GRN"))
                        {
                            //if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value), "", "", "Purchase Order Amendment"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    //FrmRandDPOSupplier_Activated("",e);
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.RnDPOSupplierSelect("Delete", Convert.ToString(GridSupplierPO.CurrentRow.Cells[0].Value),"","","");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSPoNo.Clear();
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
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPoNo.Text != "")
                {
                    GridSupplierPO.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.RnDPOSupplierSelect("TextChanged", TxtSPoNo.Text, "", "", MdlAuto.StrAccYear);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GridSupplierPO.Rows.Add();
                            GridSupplierPO.Rows[i].Cells[0].Value = dt.Rows[i]["PoNo"].ToString();
                            GridSupplierPO.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                            GridSupplierPO.Rows[i].Cells[2].Value = dt.Rows[i]["SupCode"].ToString();
                            GridSupplierPO.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
                            GridSupplierPO.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
                            GridSupplierPO.Rows[i].Cells[5].Value = dt.Rows[i]["LocationName"].ToString();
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

        private void GridSupplierPO_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSupplierPO);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridPOSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GridPOSupplier.CurrentCell.ColumnIndex == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("PurInd");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 2)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 5)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("CommonItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                }
                if (GridPOSupplier.CurrentCell.ColumnIndex == 8 && e.KeyChar != (int)Keys.Escape && e.KeyChar == (int)Keys.Enter)
                {
                    if ((Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value) != "") && Convert.ToDouble(GridPOSupplier.CurrentRow.Cells[8].Value) > 0)
                    {
                        PnlSchedule.BringToFront();
                        TxtItemcode.Text = (GridPOSupplier.CurrentRow.Cells[2].Value).ToString();
                        TxtItemName.Text = (GridPOSupplier.CurrentRow.Cells[3].Value).ToString();
                        TxtOrderQty.Text = (GridPOSupplier.CurrentRow.Cells[8].Value).ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlSuppPo_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSuppPo.SelectedTab.Text == "Edit")
                {
                    GridPOSupplier.Rows.Clear();
                    GrdSchedule.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("R & D", "Purchase Order");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen(); SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GridPOSupplier.Rows.Clear();
                        GrdSchedule.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        CmbFreight.SelectedIndex = -1;
                        CmbModeOfDis.SelectedIndex = -1;
                        CmbPOType.SelectedIndex = -1;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        PnlSchedule.Visible = false;
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtPoDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupRefNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("SupRefCode", "Tbl_RnDPOSupplierHd", "SupCode", txtSuppCode.Text, "Accyear", TxtAccYr.Text, "SupRefCode", TxtSupRefNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Reference No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtSupRefNo.Clear();
                            TxtSupRefNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupRefDt_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSupRefDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                    {
                        TxtSupRefDt.Text = "";
                        TxtSupRefDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOurRefDt_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtOurRefDt.Text != "")
                {
                    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                    {
                        TxtOurRefDt.Text = "";
                        TxtOurRefDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidupto_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtValidupto.Text != "")
                {
                    if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                    {
                        TxtValidupto.Text = "";
                        TxtValidupto.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridPOSupplier_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridPOSupplier);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSupplierPO_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSupplierPO);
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
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(label3, lblHelp, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblHelp.Visible = false;
                CodeGen();
            }
        }

        private void FrmRandDPOSupplier_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                            if (TxtSPoNo.Text == "")
                            {
                                DT = BL.POSupplierSelect("FromDt1", "", "", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, MdlAuto.StrUserName, "", "","","");
                            }
                            else if (TxtSPoNo.Text != "")
                            {
                                DT = BL.POSupplierSelect("FromDt2", TxtSPoNo.Text, "", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, MdlAuto.StrUserName, "", "","","");
                            }
                            GridSupplierPO.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GridSupplierPO.Rows.Add();
                                    GridSupplierPO.Rows[i].Cells[0].Value = DT.Rows[i]["PoNo"].ToString();
                                    GridSupplierPO.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                                    GridSupplierPO.Rows[i].Cells[2].Value = DT.Rows[i]["SupCode"].ToString();
                                    GridSupplierPO.Rows[i].Cells[3].Value = DT.Rows[i]["PartyName"].ToString();
                                    GridSupplierPO.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GridSupplierPO.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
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
                            if (TxtSPoNo.Text == "")
                            {
                                DT = BL.POSupplierSelect("FromDt1","","","", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear,MdlAuto.StrUserName,"","","","");
                            }
                            else if (TxtSPoNo.Text != "")
                            {
                                DT = BL.POSupplierSelect("FromDt2", TxtSPoNo.Text, "", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, MdlAuto.StrUserName, "", "","","");
                            }
                            GridSupplierPO.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GridSupplierPO.Rows.Add();
                                    GridSupplierPO.Rows[i].Cells[0].Value = DT.Rows[i]["PoNo"].ToString();
                                    GridSupplierPO.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                                    GridSupplierPO.Rows[i].Cells[2].Value = DT.Rows[i]["SupCode"].ToString();
                                    GridSupplierPO.Rows[i].Cells[3].Value = DT.Rows[i]["PartyName"].ToString();
                                    GridSupplierPO.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GridSupplierPO.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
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

        private void btnSchOk_Click(object sender, EventArgs e)
        {

            if (Math.Round(Convert.ToDouble(TxtOrderQty.Text)) == Math.Round(Convert.ToDouble(TxtTotSchQty.Text)))
            {

                InnerDataDel(DtData1);
                
                string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["PoNo"] = Convert.ToString(com);
                    DRow1["PurIndNo"] = Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value);
                    DRow1["ItemCode"] = Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value);
                    DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value.ToString()).ToString("dd/MM/yyyy");
                    DRow1["ScheduleQty"] = Convert.ToString(GrdSchedule.Rows[i].Cells[1].Value);
                    DRow1["RowNo"] = GridPOSupplier.CurrentRow.Index.ToString();
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocatesch = DtData1;
                }
                GridPOSupplier.Focus();
                GridPOSupplier.CurrentRow.Cells[9].Selected = true;
                GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[9];
                PnlSchedule.SendToBack();
                PnlSchedule.Visible = false;
            }
            else
            {
                MessageBox.Show("Schedule Quantity is MissMatch", SW.strCompanyName);
            }
        }


        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + txtPoNo.Text + "/" + TxtAccYr.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PurIndNo = Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value);
                        string ItemCode = Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value);
                        if ((DtData1.Rows[j - 1]["PoNo"].ToString() == InvNo && DtData1.Rows[j - 1]["PurIndNo"].ToString() == PurIndNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdSchedule_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }

        private void GrdSchedule_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }

        private void ScheduleCalc()
        {
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }
        private void GrdSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GridPOSupplier);
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GridPOSupplier.Rows.Insert(GrdSchedule.CurrentRow.Index, DataGrid);
            }
        }

        private void BtnSchCancel_Click(object sender, EventArgs e)
        {

                GrdSchedule.Rows.Clear();
                PnlSchedule.SendToBack();
                PnlSchedule.Visible = false;
                GridPOSupplier.CurrentRow.Cells[9].Selected = true;
                GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[9];
        }

        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ExciseTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("SalesTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSaleTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);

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

        private void txtSaleTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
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

        private void txtExciseTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);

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

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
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

        private void txtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSchedule_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void GrdSchedule_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void GridPOSupplier_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //if (GridPOSupplier.CurrentRow.Cells[0].Value != "" && GridPOSupplier.CurrentRow.Cells[1].Value != "" && GridPOSupplier.CurrentRow.Cells[0].Value != null && GridPOSupplier.CurrentRow.Cells[1].Value != null && (GridPOSupplier.CurrentCell.ColumnIndex == 4))
            if ((!string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value)) || !string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value))) && (GridPOSupplier.CurrentCell.ColumnIndex == 8 ))
            {
                if (Convert.ToDouble(GridPOSupplier.CurrentRow.Cells[8].Value) > 0)
                {
                    PnlSchedule.Visible = true;
                    PnlSchedule.BringToFront();
                    TxtItemcode.Text = (GridPOSupplier.CurrentRow.Cells[2].Value).ToString();
                    TxtItemName.Text = (GridPOSupplier.CurrentRow.Cells[3].Value).ToString();
                    TxtOrderQty.Text = (GridPOSupplier.CurrentRow.Cells[8].Value).ToString();

                    GrdSchedule.Rows.Clear();
                    GrdSchedule.Focus();
                    GrdSchedule.CurrentRow.Cells[1].Selected = true;
                    GrdSchedule.CurrentCell = GrdSchedule.CurrentRow.Cells[1];

                    if (DtData1.Rows.Count >= 1)
                    {
                        GrdSchedule.Rows.Clear();
                        int intCount = DtData1.Rows.Count;
                        int intRow;
                        intRow = 0;
                        if (intCount > 0)
                        {
                            string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                            for (int i = 0; i <= intCount - 1; i++)
                            {
                                if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["PurIndNo"].ToString() == GridPOSupplier.CurrentRow.Cells[0].Value.ToString()) && DtData1.Rows[i]["ItemCode"].ToString() == GridPOSupplier.CurrentRow.Cells[2].Value.ToString()))
                                {
                                    GrdSchedule.Rows.Add();
                                    GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                                    intRow++;
                                }
                            }
                            ScheduleCalc();
                        }
                    }
                }
            }
        }

        private void CmbFreight_TextChanged(object sender, EventArgs e)
        {
            //if (CmbFreight.Text == "To Pay")
            //{
            //    TxtFreight.Visible = true;
            //    TxtFreight.Tag = "N Freight";
            //}
            //else
            //{
            //    TxtFreight.Visible = false;
            //    TxtFreight.Tag = "O Freight";
            //}
        }

        private void TxtDelivery_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDelivery_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(label3, lblHelp, 0);
            }
        }

        private void TxtDelivery_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ToLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbFreight_SelectedValueChanged(object sender, EventArgs e)
        {
            //if (CmbFreight.Text == "To Pay")
            //{
            //    TxtFreight.Visible = true;
            //    TxtFreight.Tag = "N Freight";
            //}
            //else
            //{
            //    TxtFreight.Visible = false;
            //    TxtFreight.Tag = "O Freight";
            //}
        }

        private void CmbPOType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbPOType.Text.ToUpper() == "IMPORT")
                {
                    GrpCurrency.Visible = true;
                    GrpCurrency.BringToFront();
                }
                else
                {
                    GrpCurrency.Visible = false;
                }
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPOType_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbPOType.Text.ToUpper() == "IMPORT")
                {
                    GrpCurrency.Visible = true;
                }
                else
                {
                    GrpCurrency.Visible = false;
                }
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Currency");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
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

        private void txtCurrencyCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtCurrencyCode, LblHlpCurrency, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCurrencyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Currency");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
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

        private void txtCurrencyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Currency");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDPOSupplier");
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

        private void txtCurrencyCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlpCurrency.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPOType_Validated(object sender, EventArgs e)
        {
            try
            {
                if (CmbPOType.Text.ToUpper() == "IMPORT")
                {
                    GrpCurrency.Visible = true;
                    GrpCurrency.BringToFront();
                }
                else
                {
                    GrpCurrency.Visible = false;
                }
                CodeGen();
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