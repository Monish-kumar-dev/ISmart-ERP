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
    public partial class FrmPoSummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet DS = new DataSet();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DT = new DataTable();
        DataSet ds = new DataSet();


        public FrmPoSummaryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        private void FrmPoSummaryRpt_Load(object sender, EventArgs e)
        {
            _POSummFlex.Styles.Add("Data");
            _POSummFlex.BackColor = SystemColors.Info;
            _POSummFlex.ForeColor = SystemColors.InfoText;
            _POSummFlex.Styles.Add("SourceNode");
            _POSummFlex.BackColor = Color.White;
            CmbType.Text = "Supplier PO";
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "POSupp":
                        //if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtPoNo.Text=="")
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtPoNo.Text == "")
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.SupCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text != "" && txtMaterial.Text == "" && txtPoNo.Text == "") 
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_POSupplierDt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and D.ItemCode = '" + TxtItemCode.Text + "' and A.SupCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text != "" && txtMaterial.Text == "" && txtPoNo.Text == "")
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_POSupplierDt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and D.ItemCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text == "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_POSupplierDt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_POSupplierDt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and A.SupCode = '" + txtSuppCode.Text + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text != "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_POSupplierDt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and D.ItemCode = '" + TxtItemCode.Text + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text != "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        //{
                        //    SW.SWComSearch("select distinct A.PoNo,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_POSupplierHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_POSupplierDt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and D.ItemCode = '" + TxtItemCode.Text + "' and A.SupCode = '" + txtSuppCode.Text + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.PoNo", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        //}
                        if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.SupCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text != "" && txtMaterial.Text == "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode  and A.ItemCode = '" + TxtItemCode.Text + "' and A.SupCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text != "" && txtMaterial.Text == "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode  and A.ItemCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text == "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode  and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode  and A.SupCode = '" + txtSuppCode.Text + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text != "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode  and A.ItemCode = '" + TxtItemCode.Text + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text != "" && txtMaterial.Text != "" && txtPoNo.Text == "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode  and A.ItemCode = '" + TxtItemCode.Text + "' and A.SupCode = '" + txtSuppCode.Text + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtPoNo.Text != "")
                        {
                            SW.SWComSearch("select distinct A.AmdPONO,A.PoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from ViwSupPoAmdNew1 A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode  and A.SupCode = '" + txtSuppCode.Text + "'  and A.LocationCode = '" + TxtLocationCode.Text + "'  and A.AmdPONO = '" + txtPoNo.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "POSupp", "a.AmdPONO", "a.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "POService":
                        if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.ServicePoNo,A.ServicePoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_ServicePOHd A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.ServicePoNo", "a.ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.ServicePoNo,A.ServicePoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_ServicePOHd A,Tbl_VendorHd B,Tbl_Location C where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.SupCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.ServicePoNo", "a.ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.ServicePoNo,A.ServicePoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_ServicePOHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_ServicePODt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.ServicePoNo = D.ServicePoNo and D.ServiceCode = '" + TxtItemCode.Text + "' and A.SupCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.ServicePoNo", "a.ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.ServicePoNo,A.ServicePoDate,A.SupCode,B.PartyName,A.LocationCode,C.LocationName from Tbl_ServicePOHd A,Tbl_VendorHd B,Tbl_Location C,Tbl_ServicePODt D where A.SupCode = B.PartyCode and A.LocationCode = C.LocationCode and A.ServicePoNo = D.ServicePoNo and D.ServiceCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.ServicePoNo", "a.ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SupCode", "Supplier Code", "b.PartyName", "Supplier Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "POSC":
                        if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.PoNo,a.PoDt,A.SCCode,a.SCName,A.LocationCode,C.LocationName from Tbl_SCPOHd A,Tbl_Location C where   A.LocationCode = C.LocationCode and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyr = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.PoNo", "a.PoDt", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.ScCode", "SubContractor Code", "a.ScName", "SubContractor Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.PoNo,A.PoDt,A.SCCode,a.SCName,A.LocationCode,C.LocationName from Tbl_SCPOHd A,Tbl_Location C where   A.LocationCode = C.LocationCode and A.SCCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyr = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.PoNo", "a.PoDt", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.SCCode", "SubContractor Code", "a.ScName", "SubContractor Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.PoNo,A.PoDt,A.SCCode,a.SCName,A.LocationCode,C.LocationName from Tbl_SCPOHd A,Tbl_Location C,Tbl_SCPODt D where  A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and D.ItemCode = '" + TxtItemCode.Text + "' and A.SCCode ='" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyr = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.PoNo", "a.PoDt", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.ScCode", "SubContractor Code", "a.ScName", "SubContractor Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtSuppCode.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.PoNo,A.PoDt,A.SCCode,a.SCName,A.LocationCode,C.LocationName from Tbl_SCPOHd A,Tbl_Location C,Tbl_SCPODt D where A.LocationCode = C.LocationCode and A.PoNo = D.PoNo and D.ItemCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyr = '" + MdlAuto.StrAccYear + "' ", "POSupp", "a.PoNo", "a.PoDt", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "a.ScCode", "SubContractor Code", "a.ScName", "SubContractor Name", "a.LocationCode", "Location Code", "c.LocationName", "Location Name", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "Supplier":

                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B where A.SupCode = B.PartyCode and B.Approval=1 and A.LocationCode = '" + TxtLocationCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "'", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B where A.SupCode = B.PartyCode and B.Approval=1 and A.PoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text != "" && txtMaterial.Text == "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B where A.SupCode = B.PartyCode  and B.Approval=1 and A.ItemCode = '" + TxtItemCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text != "" && txtMaterial.Text != "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B where A.SupCode = B.PartyCode   and B.Approval=1 and A.MaterialType = '" + txtMaterial.Text + "' and  A.ItemCode = '" + TxtItemCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text != "" && txtMaterial.Text == "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B where A.SupCode = B.PartyCode  and B.Approval=1 and A.ItemCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text == "" && txtMaterial.Text != "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B where A.SupCode = B.PartyCode and B.Approval=1 and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.PoType = '" + CmbPoType.Text + "'", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text != "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B where A.SupCode = B.PartyCode and B.Approval=1 and A.PoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "'  and A.MaterialType = '" + txtMaterial.Text + "' and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text != "" && txtMaterial.Text != "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B  where A.SupCode = B.PartyCode  and B.Approval=1  and A.ItemCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.MaterialType = '" + txtMaterial.Text + "' and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B  where A.SupCode = B.PartyCode  and B.Approval=1   and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' and B.PartyName ='" + TxtSuppName.Text + "' and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                             else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text == "" && txtMaterial.Text == "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from ViwSupPoAmdNew1 A,Tbl_VendorHd B  where A.SupCode = B.PartyCode  and B.Approval=1   and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'and A.PoNo = '" + txtPoNo.Text + "'  and B.PartyName ='" + TxtSuppName.Text + "' and A.PoType = '" + CmbPoType.Text + "' ", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;


                    case "ServiceSupplier":

                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode = B.PartyCode and B.Approval=1 and A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode = B.PartyCode and B.Approval=1 and A.ServicePoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from Tbl_ServicePOHd A,Tbl_VendorHd B,Tbl_ServicePODt C where A.SupCode = B.PartyCode and A.ServicePoNo = C.ServicePoNo and B.Approval=1 and C.ServiceCode = '" + TxtItemCode.Text + "' and A.ServicePoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.SupCode,B.PartyName from Tbl_ServicePOHd A,Tbl_VendorHd B,Tbl_ServicePODt C where A.SupCode = B.PartyCode and A.ServicePoNo = C.ServicePoNo and B.Approval=1 and C.ServiceCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "SupCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "SCSupplier":

                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.ScCode,a.ScName from Tbl_SCPoHd A  where A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "a.ScCode", "a.SCName", this, "where", "Subcontractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct A.ScCode,a.ScName from Tbl_SCPoHd A  where  A.PoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "a.ScCode", "a.SCName", this, "where", "Subcontractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.ScCode,a.ScName from Tbl_SCPoHd A,Tbl_ScPoDt C where  A.PoNo = C.PoNo  and C.ItemCode = '" + TxtItemCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "a.ScCode", "a.SCName", this, "where", "Subcontractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct A.ScCode,a.ScName from Tbl_SCPoHd A,Tbl_ScPoDt C where  A.PoNo = C.PoNo and  C.ItemCode = '" + TxtItemCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'", "Supplier", "a.ScCode", "a.SCName", this, "where", "Subcontractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;




                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        //if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "" && txtMaterial.Text == "")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "" && txtMaterial.Text == "")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text == "")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text == "")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "" && txtMaterial.Text != "")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.MaterialType = '" + txtMaterial.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "" && txtMaterial.Text != "")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.MaterialType = '" + txtMaterial.Text + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text != "")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "'   and C.MaterialType = '" + txtMaterial.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text != "" && TxtItemCode.Text=="")
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "'  and C.MaterialType = '" + txtMaterial.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode  and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'and A.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode  and A.LocationCode = '" + TxtLocationCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode  and A.SupCode = '" + txtSuppCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'and A.LocationCode = '" + TxtLocationCode.Text + "' and A.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode  and A.SupCode = '" + txtSuppCode.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "" && txtMaterial.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode  and A.LocationCode = '" + TxtLocationCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and C.MaterialType = '" + txtMaterial.Text + "' and A.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "" && txtMaterial.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode  and A.LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "'and C.MaterialType = '" + txtMaterial.Text + "' and A.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.SupCode = '" + txtSuppCode.Text + "'  and A.Accyear = '" + MdlAuto.StrAccYear + "' and C.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwSupPoAmdNew1 A,Tbl_ItemHd B where A.ItemCode = B.ItemCode  and A.SupCode = '" + txtSuppCode.Text + "'and A.Accyear = '" + MdlAuto.StrAccYear + "' and A.PoNo = '" + txtPoNo.Text + "'  and A.MaterialType = '" + txtMaterial.Text + "' and A.LocationCode = '" + TxtLocationCode.Text + "' and A.PoType = '" + CmbPoType.Text + "' ", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;
                    case "CostCenterSup":
                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "CostCenterSup", "CostCenter", "", this, "Cost Center", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "CostCenterSup", "CostCenter", "", this, "", "Cost Center", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "CostCenterSup", "CostCenter", "", this, "", "Cost Center", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "CostCenterSup", "CostCenter", "", this, "Cost Center", "", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "" && txtMaterial.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.MaterialType = '" + txtMaterial.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "CostCenterSup", "CostCenter", "", this, "Cost Center", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "" && txtMaterial.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and C.MaterialType = '" + txtMaterial.Text + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "CostCenterSup", "CostCenter", "", this, "Cost Center", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "'   and C.MaterialType = '" + txtMaterial.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "CostCenterSup", "CostCenter", "", this, "Cost Center", "", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct isnull(CostCenter,'')CostCenter FROM Tbl_POSupplierDt A,Tbl_ItemHd B,Tbl_POSupplierHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SupCode = '" + txtSuppCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "'  and C.MaterialType = '" + txtMaterial.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "CostCenterSup", "CostCenter", "", this, "Cost Center", "", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;
                    case "Material":
                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "" && txtMaterial.Text == "" && TxtItemCode.Text=="")
                        {
                            SW.SWComSearch("select distinct C.MaterialType FROM Tbl_POSupplierDt A,Tbl_POSupplierHd C,ViwSupPoAmdNew1 D where  A.PoNo = C.PoNo and A.PoNo=D.PoNo and A.ItemCode=D.ItemCode and  C.LocationCode = '" + TxtLocationCode.Text + "'and D.Accyear = '" + MdlAuto.StrAccYear + "' and C.PoType = '" + CmbPoType.Text + "' ", "Material", "C.MaterialType", "", this, "where", "Material Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "" && txtMaterial.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct C.MaterialType FROM Tbl_POSupplierDt A,Tbl_POSupplierHd C,ViwSupPoAmdNew1 D where  A.PoNo = C.PoNo and A.PoNo=D.PoNo and A.ItemCode=D.ItemCode and C.LocationCode = '" + TxtLocationCode.Text + "' and D.Accyear = '" + MdlAuto.StrAccYear + "'and C.PoType = '" + CmbPoType.Text + "' ", "Material", "C.MaterialType", "", this, "where", "Material Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtMaterial.Text != "" && txtSuppCode.Text == "" && txtPoNo.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct C.MaterialType FROM Tbl_POSupplierDt A,Tbl_POSupplierHd C,ViwSupPoAmdNew1 D where  A.PoNo = C.PoNo and A.PoNo=D.PoNo and A.ItemCode=D.ItemCode and C.LocationCode = '" + TxtLocationCode.Text + "'and D.Accyear = '" + MdlAuto.StrAccYear + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Material", "C.MaterialType", "", this, "where", "Material Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct C.MaterialType FROM Tbl_POSupplierDt A,Tbl_POSupplierHd C,ViwSupPoAmdNew1 D where  A.PoNo = C.PoNo and A.PoNo=D.PoNo and A.ItemCode=D.ItemCode and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "'and D.Accyear = '" + MdlAuto.StrAccYear + "' and C.PoType = '" + CmbPoType.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Material", "C.MaterialType", "", this, "where", "Material Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct C.MaterialType FROM Tbl_POSupplierDt A,Tbl_POSupplierHd C,ViwSupPoAmdNew1 D where  A.PoNo = C.PoNo and A.PoNo=D.PoNo and A.ItemCode=D.ItemCode and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "'and D.Accyear = '" + MdlAuto.StrAccYear + "' and C.MaterialType = '" + txtMaterial.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "Material", "C.MaterialType", "", this, "where", "Material Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "" && txtMaterial.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct C.MaterialType FROM Tbl_POSupplierDt A,Tbl_POSupplierHd C,ViwSupPoAmdNew1 D where  A.PoNo = C.PoNo and A.PoNo=D.PoNo and A.ItemCode=D.ItemCode and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "'and D.Accyear = '" + MdlAuto.StrAccYear + "' and D.ItemCode='" + TxtItemCode.Text + "' and C.PoType = '" + CmbPoType.Text + "' ", "Material", "C.MaterialType", "", this, "where", "Material Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                              else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "" && txtMaterial.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct C.MaterialType FROM Tbl_POSupplierDt A,Tbl_POSupplierHd C,ViwSupPoAmdNew1 D where  A.PoNo = C.PoNo and A.PoNo=D.PoNo and A.ItemCode=D.ItemCode and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "'and D.Accyear = '" + MdlAuto.StrAccYear + "' and D.ItemCode='" + TxtItemCode.Text + "'  ", "Material", "C.MaterialType", "", this, "where", "Material Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;
                    case "ServiceItem":
                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ServiceCode,B.ServiceName FROM Tbl_ServicePODt A,Tbl_Service B,Tbl_ServicePOHd C where A.ServiceCode = B.ServiceCode and A.ServicePoNo = C.ServicePoNo and C.LocationCode = '" + TxtLocationCode.Text + "'", "Item", "A.ServiceCode", "B.ServiceName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ServiceCode,B.ServiceName FROM Tbl_ServicePODt A,Tbl_Service B,Tbl_ServicePOHd C where A.ServiceCode = B.ServiceCode and A.ServicePoNo = C.ServicePoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and A.ServicePoNo = '" + txtPoNo.Text + "'", "Item", "A.ServiceCode", "B.ServiceName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ServiceCode,B.ServiceName FROM Tbl_ServicePODt A,Tbl_Service B,Tbl_ServicePOHd C where A.ServiceCode = B.ServiceCode and A.ServicePoNo = C.ServicePoNo and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and A.ServicePoNo = '" + txtPoNo.Text + "'", "Item", "A.ServiceCode", "B.ServiceName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ServiceCode,B.ServiceName FROM Tbl_ServicePODt A,Tbl_Service B,Tbl_ServicePOHd C where A.ServiceCode = B.ServiceCode and A.ServicePoNo = C.ServicePoNo and C.SupCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "'", "Item", "A.ServiceCode", "B.ServiceName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "SCItem":
                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SCCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,B.CustomerPartNo FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SCCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "'", "Item", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }

                        break;
                    case "CostCenterSc":
                        if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Isnull(b.CostCenter,'') CostCenter  FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "'", "CostCenterSc", "b.CostCenter", "", this, "", "Cost Center Name", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text == "")
                        {
                            SW.SWComSearch("SELECT Isnull(b.CostCenter,'') CostCenter  FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.LocationCode = '" + TxtLocationCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "CostCenterSc", "b.CostCenter", "", this, "", "Cost Center Name", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text != "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("SELECT Isnull(b.CostCenter,'') CostCenter  FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SCCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "' and A.PoNo = '" + txtPoNo.Text + "'", "CostCenterSc", "b.CostCenter", "", this, "", "Cost Center Name", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && txtPoNo.Text == "" && txtSuppCode.Text != "")
                        {
                            SW.SWComSearch("SELECT Isnull(b.CostCenter,'') CostCenter FROM Tbl_ScPoDt A,ViwItemAllDetails B,Tbl_SCPoHd C where A.ItemCode = B.ItemCode and A.PoNo = C.PoNo and C.SCCode = '" + txtSuppCode.Text + "' and C.LocationCode = '" + TxtLocationCode.Text + "'", "CostCenterSc", "b.CostCenter", "", this, "", "Cost Center Name", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }

                        break;
                        
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "POSupp":
                        txtPoNo.Text = FrmView.listvar;
                        GrdPOFlx.Rows = 1;
                        break;
                    case "CostCenterSup":
                        TxtCostCenter.Text = FrmView.listvar;
                        break;
                    case "CostCenterSc":
                        TxtCostCenter.Text = FrmView.listvar;
                        break;
                        

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        GrdPOFlx.Rows = 1;
                        break;

                    case "Supplier":
                        txtSuppCode.Text = FrmView.listvar;
                        TxtSuppName.Text = FrmView.ListSubVar;
                        GrdPOFlx.Rows = 1;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        GrdPOFlx.Rows = 1;
                        lblHelp.Visible = false;
                        break;
                    case "Material":
                        txtMaterial.Text = FrmView.listvar;
                         GrdPOFlx.Rows = 1;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BindSubtots()
        {
            this._POSummFlex.DataSource = DT;
            this._POSummFlex.Tree.Column = 1;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                {
                    MessageBox.Show("Po Type Should not be empty",SW.strCompanyName,MessageBoxButtons.OK,MessageBoxIcon.Error);
                    CmbPoType.Focus();
                    return;
                }
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(label3, lblHelp, 0);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                    {
                        MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CmbPoType.Focus();
                        return;
                    }
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                    {
                        MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CmbPoType.Focus();
                        return;
                    }
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void txtPoNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(txtPoNo, lblHelp, 0);
        }

        private void txtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier PO")
                    {
                        Callsearch("POSupp");
                    }
                    else if (CmbType.Text == "Service PO")
                    {
                        Callsearch("POService");
                    }
                    else if (CmbType.Text == "Subcontractor PO")
                    {
                        Callsearch("POSC");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    txtPoNo.Clear();
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Supplier PO")
                {
                    Callsearch("POSupp");
                }
                else if (CmbType.Text == "Service PO")
                {
                    Callsearch("POService");
                }
                else if (CmbType.Text == "Subcontractor PO")
                {
                    Callsearch("POSC");
                }

                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier PO")
                    {
                        Callsearch("POSupp");
                    }
                    else if (CmbType.Text == "Service PO")
                    {
                        Callsearch("POService");
                    }
                    else if (CmbType.Text == "Subcontractor PO")
                    {
                        Callsearch("POSC");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtPoNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPoNo_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtSuppName, lblHelp, 0);
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier PO")
                    {
                        Callsearch("Supplier");
                    }
                    else if (CmbType.Text == "Service PO")
                    {
                        Callsearch("ServiceSupplier");
                    }
                    else if (CmbType.Text == "Subcontractor PO")
                    {
                        Callsearch("SCSupplier");
                    }

                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    txtSuppCode.Clear();
                    TxtSuppName.Clear();
                    e.SuppressKeyPress = false;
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier PO")
                    {
                        Callsearch("Supplier");
                    }
                    else if (CmbType.Text == "Service PO")
                    {
                        Callsearch("ServiceSupplier");
                    }
                    else if (CmbType.Text == "Subcontractor PO")
                    {
                        Callsearch("SCSupplier");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtSuppCode.Clear();
                TxtSuppName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (CmbType.Text == "Supplier PO")
                {
                    Callsearch("Supplier");
                }
                else if (CmbType.Text == "Service PO")
                {
                    Callsearch("ServiceSupplier");
                }
                else if (CmbType.Text == "Subcontractor PO")
                {
                    Callsearch("SCSupplier");
                }


                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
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
      
        }

        private void DTP1_Validated(object sender, EventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
                {
                    TxtFrom.Text = "";
                    MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
         
        }


        private void DTP2_Validated(object sender, EventArgs e)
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {


                if (CmbType.Text == "")
                {
                    CmbType.Text = "Supplier PO";
                }

                if (TxtLocationCode.Text != "")
                {
                    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPOFlx.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdPOFlx.Tree.Column = 0;
                    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GrdPOFlx.Cols - 1, true);


                    if (CmbType.Text == "Supplier PO")
                    {
                        SupplierPOProcess();

                    }
                    else if (CmbType.Text == "Service PO")
                    {
                        ServicePOProcess();
                    }
                    else if (CmbType.Text == "Subcontractor PO")
                    {
                        SCPOProcess();

                    }

                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.White);
                    GrdPOFlx.AutoSizeCols();
                    GrdPOFlx.set_ColWidth(4, 225);



                }

          


                else
                {
                    MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                }
            }

            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void btnRefresh_Click(object sender, EventArgs e)
        {
            //_flex.SetDataBinding(null, string.Empty);
            //ds.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            txtSuppCode.Clear();
            TxtSuppName.Clear();
            txtPoNo.Clear();
            TxtFrom.Clear();
            txtMaterial.Clear();
            CmbPoType.SelectedIndex = -1;
            TxtTo.Clear();
            CmbType.Text = "Supplier PO";
            GrdPOFlx.Rows = 1;
            GrdPOFlx.Clear();
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            //_flex.Rows.Count = 1;
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            //SW.VisibleF1Hlp(TxtItemName, lblHelp, 0);
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (CmbType.Text == "Supplier PO")
            //    {
            //        Callsearch("Item");
            //    }
            //    else if (CmbType.Text == "Service PO")
            //    {
            //        Callsearch("ServiceItem");
            //    }
            //    else if (CmbType.Text == "Subcontractor PO")
            //    {
            //        Callsearch("SCItem");
            //    }

            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
            //    FrmV.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        if (CmbType.Text == "Supplier PO")
            //        {
            //            Callsearch("Item");
            //        }
            //        else if (CmbType.Text == "Service PO")
            //        {
            //            Callsearch("ServiceItem");
            //        }
            //        else if (CmbType.Text == "Subcontractor PO")
            //        {
            //            Callsearch("SCItem");
            //        } 

            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
            //        FrmV.Show(this);
            //    }
            //    else
            //    {
            //       TxtItemCode.Clear();
            //        TxtItemName.Clear();
            //        e.SuppressKeyPress = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            //    {
            //        if (CmbType.Text == "Supplier PO")
            //        {
            //            Callsearch("Item");
            //        }
            //        else if (CmbType.Text == "Service PO")
            //        {
            //            Callsearch("ServiceItem");
            //        }
            //        else if (CmbType.Text == "Subcontractor PO")
            //        {
            //            Callsearch("SCItem");
            //        }
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //    TxtItemCode.Clear();
            //    TxtItemName.Clear();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            //lblHelp.Visible = false;
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdPOFlx.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            _POSummFlex.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmPoSummaryRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

        private void FrmPoSummaryRpt_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        // customize grid display to show selected columns, captions, formats, and data maps
        void _flex_SetupColumns(object sender, System.EventArgs e)
        {
            // get grid that was just bound
            C1FlexDataTree grid = sender as C1FlexDataTree;
            if (grid == null || grid.DataSource == null)
                return;

            // get source DataTable
            CurrencyManager cm = (CurrencyManager)BindingContext[grid.DataSource, grid.DataMember];
            DataTable dt = ((DataView)cm.List).Table;

            // apply custom column order, captions, format
            string[] columns = dt.ExtendedProperties["ShowColumns"] as string[];
            if (columns != null)
            {
                SetupColumns(grid, columns);
            }

            // apply custom data maps
            foreach (Column gridColumn in grid.Cols)
            {
                DataColumn dataColumn = dt.Columns[gridColumn.Name];
                if (dataColumn == null) continue;
                gridColumn.DataMap = dataColumn.ExtendedProperties["DataMap"] as IDictionary;
                if (gridColumn.DataMap != null)
                {
                    gridColumn.TextAlign = TextAlignEnum.LeftCenter;
                }
            }

            // all done, autosize to show mapped data
            if (grid.AutoResize)
            {
                grid.AutoSizeCols(12);
            }
        }

        void SetupColumns(C1FlexDataTree grid, string[] columns)
        {
            // initialize column position
            int position = grid.Cols.Fixed;

            // apply column information
            foreach (string s in columns)
            {
                // split column info (name, caption, format)
                string[] columnInfo = s.Split(',');
                Column column = grid.Cols[columnInfo[0].Trim()];
                if (column != null)
                {
                    column.Move(position);
                    position++;

                    // apply caption
                    if (columnInfo.Length > 1)
                        column.Caption = columnInfo[1].Trim();

                    // apply format
                    if (columnInfo.Length > 2)
                        column.Format = columnInfo[2].Trim();
                }
            }

            // hide all other columns
            for (int i = position; i < grid.Cols.Count; i++)
            {
                grid.Cols[i].Visible = false;
            }
        }


        private void SupplierPOProcess()
        {
            DataSet DS = new DataSet();
            string TaxCode, TaxPer, status;
            Double OrdQty = 0.00, Amount = 0.00, CGstAmount = 0.00, SGstAmount = 0.00, IGstAmount = 0.00, UGstAmount = 0.00, TotalAmount = 0.00, Grandtotal = 0.00, PackFwdAmt = 0.00, Charges = 0.00, Freight = 0.00, NetAmt=0.00;
            DS = BL.SelectPOSummRptDS(TxtLocationCode.Text, txtPoNo.Text, txtSuppCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess", CmbPoType.Text, txtMaterial.Text, TxtCostCenter.Text,comboBox1.Text);
            if (DS.Tables[0].Rows.Count > 0)
            {
                #region FlexGrid
                GrdPOFlx.Rows = 1;
                GrdPOFlx.Cols = 28;
                GrdPOFlx.FrozenCols = 3;
                GrdPOFlx[0, 0] = "PO No";
                GrdPOFlx[0, 1] = "PO Date";
                GrdPOFlx[0, 2] = "Revision NO";
                GrdPOFlx[0, 3] = "Supplier Name";
                GrdPOFlx[0, 4] = "Item Code";
                GrdPOFlx[0, 5] = "Customer PartNo";
                
                GrdPOFlx[0, 6] = "Item Name";
                GrdPOFlx[0, 7] = "PO Qty";
                GrdPOFlx[0, 8] = "Uom";
                GrdPOFlx[0, 9] = "PurchaseUom";
                GrdPOFlx[0, 10] = "Rate";
                GrdPOFlx[0, 11] = "Amount";
                GrdPOFlx[0, 12] = "SubTotal";
                //GrdPOFlx[0, 11] = "ED Tax (%)";
                //GrdPOFlx[0, 12] = "ED Amount";
                //GrdPOFlx[0, 13] = "Tax Type";
                //GrdPOFlx[0, 14] = "Tax (%)";
                //GrdPOFlx[0, 15] = "Tax Amount";

                GrdPOFlx[0, 13] = "GST (%)";
                GrdPOFlx[0, 14] = "CGST (%)";
                GrdPOFlx[0, 15] = "SGST (%)";
                GrdPOFlx[0, 16] = "IGST (%)";
                GrdPOFlx[0, 17] = "UTGST (%)";

                GrdPOFlx[0, 18] = "CGST Amount";
                GrdPOFlx[0, 19] = "SGST Amount";
                GrdPOFlx[0, 20] = "IGST Amount";
                GrdPOFlx[0, 21] = "UTGST Amount";
                GrdPOFlx[0, 22] = "Total Tax Amount";

                GrdPOFlx[0, 23] = "Packing Amount";
                GrdPOFlx[0, 24] = "Other Charges";
                GrdPOFlx[0, 25] = "Freight";
                GrdPOFlx[0, 26] = "Net Amount";


          GrdPOFlx[0, 27] = "Status";


                GrdPOFlx.OutlineCol = 0;
                GrdPOFlx.set_ColWidth(0, 220);

                //GrdPOFlx.DataSource = DS.Tables[0];

                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    Cursor.Current = Cursors.WaitCursor;
                    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                    GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

                    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = DS.Tables[0].Rows[i]["AmdPONO"].ToString();

                    GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(DS.Tables[0].Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    if (Convert.ToInt16(DS.Tables[0].Rows[i]["RevisionNo"]) == 1)
                    {
                        GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["RevisionNo"].ToString();
                    }
                    else
                    {
                        GrdPOFlx[GrdPOFlx.Rows - 1, 2] = "";
                    }
                    GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["SupplierName"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[0].Rows[i]["Grandtotal"].ToString();
                    TaxCode = SW.SWGet_Name("EDTaxCode", "Tbl_POSupplierHd", "PONo", DS.Tables[0].Rows[i]["PoNo"].ToString());
                    TaxPer = Convert.ToString(SW.SWGetTblFld("Percentage", "Tbl_TaxMaster", "TaxCode", TaxCode, "", "", "", ""));
                    //GrdPOFlx[GrdPOFlx.Rows - 1, 11] = TaxPer;
                    //GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[0].Rows[i]["EDAmt"].ToString();
                    //GrdPOFlx[GrdPOFlx.Rows - 1, 13] = DS.Tables[0].Rows[i]["TaxType"].ToString();
                    //GrdPOFlx[GrdPOFlx.Rows - 1, 14] = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                    //GrdPOFlx[GrdPOFlx.Rows - 1, 15] = DS.Tables[0].Rows[i]["TaxAmt"].ToString();



                    GrdPOFlx[GrdPOFlx.Rows - 1, 23] = DS.Tables[0].Rows[i]["PackFwdAmt"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 24] = DS.Tables[0].Rows[i]["Charges"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 25] = DS.Tables[0].Rows[i]["Freight"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 26] = DS.Tables[0].Rows[i]["NetAmt"].ToString();
                    Grandtotal = Grandtotal + Convert.ToDouble(DS.Tables[0].Rows[i]["Grandtotal"].ToString());
                    PackFwdAmt = PackFwdAmt + Convert.ToDouble(DS.Tables[0].Rows[i]["PackFwdAmt"].ToString());
                    Charges = Charges + Convert.ToDouble(DS.Tables[0].Rows[i]["Charges"].ToString());
                    Freight = Freight + Convert.ToDouble(DS.Tables[0].Rows[i]["Freight"].ToString());
                    NetAmt = NetAmt + Convert.ToDouble(DS.Tables[0].Rows[i]["NetAmt"].ToString());
                    //status =  Convert.ToString(DS.Tables[0].Rows[i]["Status"].ToString());



                    if (DS.Tables[2].Rows.Count > 0)
                    {
                        for (int j = 0; j < DS.Tables[1].Rows.Count; j++)
                        {
                            if (DS.Tables[0].Rows[i]["PoNo"].ToString() == DS.Tables[1].Rows[j]["PoNo"].ToString())
                            {

                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                                GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[1].Rows[j]["ItemCode"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 5] = DS.Tables[1].Rows[j]["CustPartNo"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[1].Rows[j]["ItemName"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[1].Rows[j]["OrdQty"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[1].Rows[j]["UOM"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[1].Rows[j]["PurchaseUom"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[1].Rows[j]["Rate"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[1].Rows[j]["Amount"].ToString();


                                GrdPOFlx[GrdPOFlx.Rows - 1, 13] = DS.Tables[1].Rows[j]["GstPercentage"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 14] = DS.Tables[1].Rows[j]["CGstPercentage"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 15] = DS.Tables[1].Rows[j]["SGstPercentage"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 16] = DS.Tables[1].Rows[j]["IGstPercentage"].ToString();

                                GrdPOFlx[GrdPOFlx.Rows - 1, 17] = DS.Tables[1].Rows[j]["UGstPercentage"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 18] = DS.Tables[1].Rows[j]["CGstAmount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 19] = DS.Tables[1].Rows[j]["SGstAmount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 20] = DS.Tables[1].Rows[j]["IGstAmount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 21] = DS.Tables[1].Rows[j]["UGstAmount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 22] = DS.Tables[1].Rows[j]["TotalAmount"].ToString();
                               // GrdPOFlx[GrdPOFlx.Rows - 1, 27] = DS.Tables[1].Rows[j]["Status"].ToString();


                                GrdPOFlx[GrdPOFlx.Rows - 1, 27] = DS.Tables[1].Rows[j]["Status"].ToString();

                                //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPrjopertySettings.flexcpFontItalic, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);
                                //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPrjopertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.DarkBlue);
                                OrdQty = OrdQty + Convert.ToDouble(DS.Tables[1].Rows[j]["OrdQty"].ToString());
                                Amount = Amount + Convert.ToDouble(DS.Tables[1].Rows[j]["Amount"].ToString());
                                CGstAmount = CGstAmount + Convert.ToDouble(DS.Tables[1].Rows[j]["CGstAmount"].ToString());
                                SGstAmount = SGstAmount + Convert.ToDouble(DS.Tables[1].Rows[j]["SGstAmount"].ToString());
                                IGstAmount = IGstAmount + Convert.ToDouble(DS.Tables[1].Rows[j]["IGstAmount"].ToString());
                                UGstAmount = UGstAmount + Convert.ToDouble(DS.Tables[1].Rows[j]["UGstAmount"].ToString());
                                TotalAmount = TotalAmount + Convert.ToDouble(DS.Tables[1].Rows[j]["TotalAmount"].ToString());


                            }
                        }
                    }
                }
                //int k = 0;
                //k = GrdPOFlx.Rows.Count;
                //GrdPOFlx.Rows.Add();
                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
               // GrdPOFlx.Rows[GrdPOFlx.Rows - 1].StyleNew.BackColor = Color.LightGray;
                GrdPOFlx[GrdPOFlx.Rows - 1, 7] = OrdQty.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 11] = Amount.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 18] = CGstAmount.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 19] = SGstAmount.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 20] = IGstAmount.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 21] = UGstAmount.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 22] = TotalAmount.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 12] = Grandtotal.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 23] = PackFwdAmt.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 24] = Charges.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 25] = Freight.ToString("F2");
                GrdPOFlx[GrdPOFlx.Rows - 1, 26] = NetAmt.ToString("F2");

               // GrdPOFlx[GrdPOFlx.Rows - 1, 27] = NetAmt.ToString("F2");



                GrdPOFlx[GrdPOFlx.Rows - 1, 27] = NetAmt.ToString("F2");


                GrdPOFlx.AutoSizeCols();

                
                //GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
//GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);                
                //GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";

                //for (int i = 0; i < GrdPOFlx.Cols; i++)
                //{
                //    GrdPOFlx[GrdPOFlx.Rows - 1, i] = GrdPOFlx.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 1, i, GrdPOFlx.Rows - 1, i);
                //}

                //GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[3].Rows[0]["Amount"].ToString();
                ////GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[2].Rows[0]["EDAmt"].ToString();
                ////GrdPOFlx[GrdPOFlx.Rows - 1, 15] = DS.Tables[2].Rows[0]["TaxAmt"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 23] = DS.Tables[2].Rows[0]["PackFwdAmt"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 24] = DS.Tables[2].Rows[0]["Charges"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 25] = DS.Tables[2].Rows[0]["Freight"].ToString();

                ////ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = ProdMacVsSum.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, ProdMacVsSum.Rows - 1, i);
                ////GrdPOFlx[GrdPOFlx.Rows - 1, 23] = DS.Tables[0].Rows[0]["NetAmt"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[3].Rows[0]["OrdQty"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[3].Rows[0]["Amount"].ToString();

                //GrdPOFlx[GrdPOFlx.Rows - 1, 18] = DS.Tables[3].Rows[0]["CGstAmount"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 19] = DS.Tables[3].Rows[0]["SGstAmount"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 20] = DS.Tables[3].Rows[0]["IGstAmount"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 21] = DS.Tables[3].Rows[0]["UGstAmount"].ToString();
                //GrdPOFlx[GrdPOFlx.Rows - 1, 22] = DS.Tables[3].Rows[0]["FinalAmount"].ToString();

              
                #endregion
            }
        }

        private void ServicePOProcess()
        {
            DataSet DS = new DataSet();
            string TaxCode, TaxPer;

            DS = BL.SelectServicePOSummRptDS(TxtLocationCode.Text, txtPoNo.Text, txtSuppCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess", comboBox1.Text);
            if (DS.Tables[0].Rows.Count > 0)
            {
                #region FlexGrid
                GrdPOFlx.Rows = 1;
                GrdPOFlx.Cols = 21;
                GrdPOFlx.FrozenCols = 2;
                GrdPOFlx[0, 0] = "PO No";
                GrdPOFlx[0, 1] = "PO Date";
                GrdPOFlx[0, 2] = "Supplier Name";
                GrdPOFlx[0, 3] = "Service Code";
                GrdPOFlx[0, 4] = "Service Name";
                GrdPOFlx[0, 5] = "PO Qty";
                GrdPOFlx[0, 6] = "Uom";
                GrdPOFlx[0, 7] = "Rate";
                GrdPOFlx[0, 8] = "Amount";
                GrdPOFlx[0, 9] = "SubTotal";
                GrdPOFlx[0, 10] = "ServiceTax (%)";
                GrdPOFlx[0, 11] = "ServiceTax Amount";
                GrdPOFlx[0, 12] = "Tax Type";
                GrdPOFlx[0, 13] = "Tax (%)";
                GrdPOFlx[0, 14] = "Tax Amount";
                GrdPOFlx[0, 15] = "Packing Amount";
                GrdPOFlx[0, 16] = "Other Charges";
                GrdPOFlx[0, 17] = "Freight";
                GrdPOFlx[0, 18] = "Net Amount";
                GrdPOFlx[0, 19] = "Service Description";

              //  GrdPOFlx[0, 20] = "Status";

                GrdPOFlx[0, 20] = "Status";


                GrdPOFlx.OutlineCol = 0;
                GrdPOFlx.set_ColWidth(0, 220);
                GrdPOFlx.set_ColWidth(1, 125);
                GrdPOFlx.set_ColWidth(2, 250);

                //GrdPOFlx.DataSource = DS.Tables[0];
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                    GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

                    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = DS.Tables[0].Rows[i]["ServicePoNo"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ServicePoDate"]).ToString("dd/MM/yyyy");
                    GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["SupplierName"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[0].Rows[i]["Grandtotal"].ToString();
                    //TaxCode = SW.SWGet_Name("EDTaxCode", "Tbl_servicepohd", "ServicePONo", DS.Tables[0].Rows[i]["ServicePoNo"].ToString());
                    TaxPer = DS.Tables[0].Rows[i]["TaxPer"].ToString(); 
                        //Convert.ToString(SW.SWGetTblFld("Percentage", "Tbl_TaxMaster", "TaxCode", TaxCode, "", "", "", ""));
                    GrdPOFlx[GrdPOFlx.Rows - 1, 10] = TaxPer;
                    GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[0].Rows[i]["EDAmt"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[0].Rows[i]["TaxType"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 13] = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 14] = DS.Tables[0].Rows[i]["TaxAmt"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 15] = DS.Tables[0].Rows[i]["PackFwdAmt"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 16] = DS.Tables[0].Rows[i]["Charges"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 17] = DS.Tables[0].Rows[i]["Freight"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 18] = DS.Tables[0].Rows[i]["NetAmt"].ToString();

                   // GrdPOFlx[GrdPOFlx.Rows - 1, 20] = DS.Tables[0].Rows[i]["Status"].ToString();


                    GrdPOFlx[GrdPOFlx.Rows - 1, 20] = DS.Tables[0].Rows[i]["Status"].ToString();



                    if (DS.Tables[1].Rows.Count > 0)
                    {
                        for (int j = 0; j < DS.Tables[1].Rows.Count; j++)
                        {
                            if (DS.Tables[0].Rows[i]["ServicePONo"].ToString() == DS.Tables[1].Rows[j]["ServicePONo"].ToString())
                            {

                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                                GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[1].Rows[j]["ServiceCode"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[1].Rows[j]["ServiceName"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 5] = DS.Tables[1].Rows[j]["OrdQty"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[1].Rows[j]["UOM"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[1].Rows[j]["Rate"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[1].Rows[j]["Amount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 19] = DS.Tables[1].Rows[j]["Remarks"].ToString();
                            }
                        }
                    }
                }

                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                int cnt = DS.Tables[0].Rows.Count;
                GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[2].Rows[0]["Grandtotal"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[2].Rows[0]["EDAmt"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 14] = DS.Tables[2].Rows[0]["TaxAmt"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 15] = DS.Tables[2].Rows[0]["PackFwdAmt"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 16] = DS.Tables[2].Rows[0]["Charges"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 17] = DS.Tables[2].Rows[0]["Freight"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 18] = DS.Tables[2].Rows[0]["NetAmt"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 5] = DS.Tables[3].Rows[0]["OrdQty"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[3].Rows[0]["Amount"].ToString();

                GrdPOFlx.set_ColHidden(12, false);
                GrdPOFlx.set_ColHidden(13, false);
                GrdPOFlx.set_ColHidden(14, false);


                #endregion
            }

        }

        private void SCPOProcess()
        {
            DataSet DS = new DataSet();
            string TaxCode, TaxPer;

            DS = BL.SelectSCPOSummRptDS(TxtLocationCode.Text, txtPoNo.Text, txtSuppCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess", TxtCostCenter.Text, comboBox1.Text);
            if (DS.Tables[0].Rows.Count > 0)
            {
                #region FlexGrid
                GrdPOFlx.Rows = 1;
                GrdPOFlx.Cols = 32;
                GrdPOFlx.FrozenCols = 3;
                GrdPOFlx[0, 0] = "PO No";
                GrdPOFlx[0, 1] = "PO Date";
                GrdPOFlx[0, 2] = "Revision No";
                GrdPOFlx[0, 3] = "Subcontractor Name";
                GrdPOFlx[0, 4] = "Item Code";
                GrdPOFlx[0, 5] = "Customer PartNo";
                GrdPOFlx[0, 6] = "Item Name";
                GrdPOFlx[0, 7] = "Operation Code";
                GrdPOFlx[0, 8] = "Operation Name";
                GrdPOFlx[0, 9] = "PO Qty";
                GrdPOFlx[0, 10] = "Uom";
                GrdPOFlx[0, 11] = "Rate";
                GrdPOFlx[0, 12] = "Amount";
                GrdPOFlx[0, 13] = "SubTotal";
                GrdPOFlx[0, 14] = "Service Tax (%)";
                GrdPOFlx[0, 15] = "Service Amount";
                GrdPOFlx[0, 16] = "Tax Amount";

                GrdPOFlx[0, 17] = "GST (%)";
                GrdPOFlx[0, 18] = "CGST (%)";
                GrdPOFlx[0, 19] = "SGST (%)";
                GrdPOFlx[0, 20] = "IGST (%)";
                GrdPOFlx[0, 21] = "UTGST (%)";

                GrdPOFlx[0, 22] = "CGST Amount";
                GrdPOFlx[0, 23] = "SGST Amount";
                GrdPOFlx[0, 24] = "IGST Amount";
                GrdPOFlx[0, 25] = "UTGST Amount";

                GrdPOFlx[0, 26] = "Packing Amount";
                GrdPOFlx[0, 27] = "Other Charges";
                GrdPOFlx[0, 28] = "Freight";
                GrdPOFlx[0, 30] = "Net Amount";

               // GrdPOFlx[0, 31] = "Status";


                GrdPOFlx[0, 31] = "Status";


                GrdPOFlx.OutlineCol = 0;
                GrdPOFlx.set_ColWidth(0, 220);
                GrdPOFlx.set_ColWidth(1, 125);
                GrdPOFlx.set_ColWidth(2, 250);

                //GrdPOFlx.DataSource = DS.Tables[0];
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GrdPOFlx.Rows = GrdPOFlx.Rows + 1;

                    GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                    GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);

                    GrdPOFlx[GrdPOFlx.Rows - 1, 0] = DS.Tables[0].Rows[i]["SubConPoAmdNo"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(DS.Tables[0].Rows[i]["PoDt"]).ToString("dd/MM/yyyy");
                    if (Convert.ToInt16(DS.Tables[0].Rows[i]["RevisionNo"]) == 1)
                    {
                        GrdPOFlx[GrdPOFlx.Rows - 1, 2] = DS.Tables[0].Rows[i]["RevisionNo"].ToString();
                    }
                    else
                    {
                        GrdPOFlx[GrdPOFlx.Rows - 1, 2] = "";
                    }
                    GrdPOFlx[GrdPOFlx.Rows - 1, 3] = DS.Tables[0].Rows[i]["SupplierName"].ToString();
                    GrdPOFlx[GrdPOFlx.Rows - 1, 13] = DS.Tables[0].Rows[i]["Grandtotal"].ToString();

                    TaxCode = SW.SWGet_Name("Code", "Tbl_SCPOHd", "PONo", DS.Tables[0].Rows[i]["PoNo"].ToString());
                    if (TaxCode != "")
                    {
                        TaxPer = Convert.ToString(SW.SWGetTblFld("Percentage", "Tbl_TaxMaster", "TaxCode", TaxCode, "", "", "", ""));
                        GrdPOFlx[GrdPOFlx.Rows - 1, 14] = TaxPer;
                        GrdPOFlx[GrdPOFlx.Rows - 1, 15] = DS.Tables[0].Rows[i]["EDAmt"].ToString();
                    }
                    GrdPOFlx[GrdPOFlx.Rows - 1, 27] = "0";
                    GrdPOFlx[GrdPOFlx.Rows - 1, 28] = "0";
                    GrdPOFlx[GrdPOFlx.Rows - 1, 29] = "0";
                    GrdPOFlx[GrdPOFlx.Rows - 1, 30] = DS.Tables[0].Rows[i]["NetAmt"].ToString();
                   // GrdPOFlx[GrdPOFlx.Rows - 1, 31] = DS.Tables[0].Rows[i]["Status"].ToString();

                    if (DS.Tables[1].Rows.Count > 0)
                    {
                        for (int j = 0; j < DS.Tables[1].Rows.Count; j++)
                        {
                            if (DS.Tables[0].Rows[i]["PoNo"].ToString() == DS.Tables[1].Rows[j]["PoNo"].ToString())
                            {

                                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                                GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, false);
                                GrdPOFlx[GrdPOFlx.Rows - 1, 4] = DS.Tables[1].Rows[j]["ItemCode"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 5] = DS.Tables[1].Rows[j]["CustPartNo"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 6] = DS.Tables[1].Rows[j]["ItemName"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 7] = DS.Tables[1].Rows[j]["OperationCode"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 8] = DS.Tables[1].Rows[j]["OperationName"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[1].Rows[j]["OrdQty"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 10] = DS.Tables[1].Rows[j]["UOM"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 11] = DS.Tables[1].Rows[j]["Rate"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[1].Rows[j]["Amount"].ToString();


                                GrdPOFlx[GrdPOFlx.Rows - 1, 17] = DS.Tables[1].Rows[j]["TaxPer"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 18] = DS.Tables[1].Rows[j]["CGSTPer"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 19] = DS.Tables[1].Rows[j]["SGSTPer"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 20] = DS.Tables[1].Rows[j]["IGSTPer"].ToString();

                                GrdPOFlx[GrdPOFlx.Rows - 1, 21] = DS.Tables[1].Rows[j]["UTGSTPer"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 22] = DS.Tables[1].Rows[j]["CGSTAmount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 23] = DS.Tables[1].Rows[j]["SGSTAmount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 24] = DS.Tables[1].Rows[j]["IGSTAmount"].ToString();
                                GrdPOFlx[GrdPOFlx.Rows - 1, 25] = DS.Tables[1].Rows[j]["UTGSTAmount"].ToString();

                              //  GrdPOFlx[GrdPOFlx.Rows - 1, 31] = DS.Tables[1].Rows[j]["Status"].ToString();


                                GrdPOFlx[GrdPOFlx.Rows - 1, 31] = DS.Tables[1].Rows[j]["Status"].ToString();


                            }
                        }
                    }
                }

                GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                GrdPOFlx.set_IsSubtotal(GrdPOFlx.Rows - 1, true);
                GrdPOFlx.set_RowOutlineLevel(GrdPOFlx.Rows - 1, 0);
                GrdPOFlx[GrdPOFlx.Rows - 1, 0] = "Total:";
                GrdPOFlx[GrdPOFlx.Rows - 1, 13] = DS.Tables[2].Rows[0]["Grandtotal"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 15] = DS.Tables[2].Rows[0]["EDAmt"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 20] = DS.Tables[2].Rows[0]["NetAmt"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 9] = DS.Tables[3].Rows[0]["Qty"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 12] = DS.Tables[3].Rows[0]["Amount"].ToString();

                GrdPOFlx[GrdPOFlx.Rows - 1, 22] = DS.Tables[3].Rows[0]["CGSTAmount"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 23] = DS.Tables[3].Rows[0]["SGSTAmount"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 24] = DS.Tables[3].Rows[0]["IGSTAmount"].ToString();
                GrdPOFlx[GrdPOFlx.Rows - 1, 25] = DS.Tables[3].Rows[0]["UTGSTAmount"].ToString();
                GrdPOFlx.set_ColHidden(15, true);
                GrdPOFlx.set_ColHidden(16, true);
                //GrdPOFlx.set_ColHidden(17, true);
                //GrdPOFlx.set_ColHidden(18, true);
                #endregion
            }

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Supplier PO")
                {
                    Callsearch("Item");
                }
                else if (CmbType.Text == "Service PO")
                {
                    Callsearch("ServiceItem");
                }
                else if (CmbType.Text == "Subcontractor PO")
                {
                    Callsearch("SCItem");
                }

                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                FrmV.Show(this);
            
            
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtItemCode, lblHelp, 0);
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier PO")
                    {
                        Callsearch("Item");
                    }
                    else if (CmbType.Text == "Service PO")
                    {
                        Callsearch("ServiceItem");
                    }
                    else if (CmbType.Text == "Subcontractor PO")
                    {
                        Callsearch("SCItem");
                    }

                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier PO")
                    {
                        Callsearch("Item");
                    }
                    else if (CmbType.Text == "Service PO")
                    {
                        Callsearch("ServiceItem");
                    }
                    else if (CmbType.Text == "Subcontractor PO")
                    {
                        Callsearch("SCItem");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtItemCode.Clear();
                TxtItemName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Supplier PO")
            {
                CmbPoType.Visible = true;
                LblPoType.Visible = true;
                lblMaterial.Visible = true;
                txtMaterial.Visible = true;
            }
            else
            {
                CmbPoType.Visible = false;
                LblPoType.Visible = false;
                lblMaterial.Visible = false;
                txtMaterial.Visible = false;
            }

           TxtLocationCode.Clear();
           TxtLocationName.Clear();
           txtPoNo.Clear();
           txtSuppCode.Clear();
           TxtSuppName.Clear();
           TxtItemCode.Clear();
           TxtItemName.Clear();
           //CmbType.Text = "Supplier PO";
           GrdPOFlx.Rows = 1;
            
        }

        private void CmbPoType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            txtPoNo.Clear();
            txtSuppCode.Clear();
            TxtSuppName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            //CmbType.Text = "Supplier PO";
            GrdPOFlx.Rows = 1;
            
        }

        private void txtMaterial_Enter(object sender, EventArgs e)
        {
            lblhelpmaterial.Visible = true;
        }

        private void txtMaterial_Leave(object sender, EventArgs e)
        {
            lblhelpmaterial.Visible = false;
        }

        private void txtMaterial_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                    {
                        MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CmbPoType.Focus();
                        return;
                    }
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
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

        private void txtMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                    {
                        MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CmbPoType.Focus();
                        return;
                    }
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMaterial_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                {
                    MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbPoType.Focus();
                    return;
                }
                Callsearch("Material");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenter_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                {
                    MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbPoType.Focus();
                    return;
                    Callsearch("CostCenterSup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("CostCenterSc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                    FrmV.Show(this);
                }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenter_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                    {
                        MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CmbPoType.Focus();
                        return;
                        Callsearch("CostCenterSup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("CostCenterSc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                        FrmV.Show(this);
                    }
                   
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

        private void TxtCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text == "Supplier PO" && CmbPoType.Text == "")
                    {
                        MessageBox.Show("Po Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CmbPoType.Focus();
                        return;
                        Callsearch("CostCenterSup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("CostCenterSc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PoSummRpt");
                        FrmV.Show(this);
                    }
                   
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/03/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        }

        private void TxtTo_Validated(object sender, EventArgs e)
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

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdPOFlx.Rows = 1;
        }
    }
}
