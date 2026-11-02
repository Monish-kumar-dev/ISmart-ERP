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
    public partial class FrmRecInspRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet DS = new DataSet();
        DataTable dt = new DataTable();

        public FrmRecInspRpt()
        {
            InitializeComponent();
        }

        private void FrmRecInspRpt_Load(object sender, EventArgs e)
        {
            CmbPrint.SelectedIndex = 1;

            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        #region CallSearch
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "GRNSupp":
                        if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text == "" && TxtInspectionNo.Text =="")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text != "" && TxtItemCode.Text == "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "'  and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text == "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "'  and InspNo='" + TxtInspectionNo.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text != "" && TxtItemCode.Text != "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and InspNo='" + TxtInspectionNo.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text != "" && TxtItemCode.Text == "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and InspNo='" + TxtInspectionNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        //else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        //{
                        //    SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and InspNo='" + TxtInspectionNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}

                        else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text != "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and InspNo='" + TxtInspectionNo + "' and SuppCode='" + TxtSupplierCode.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                     
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "Supplier":

                        if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtItemCode.Text == "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType in ('Supplier','Both')  and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtItemCode.Text == "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType in ('Supplier','Both') and Grnno='" + TxtGrnNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType in ('Supplier','Both') and ItemCode='" + TxtItemCode.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtItemCode.Text == "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType in ('Supplier','Both') and Inspno='" + TxtInspectionNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtItemCode.Text != "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType in ('Supplier','Both') and Grnno='" + TxtGrnNo.Text + "' and ItemCode='" + TxtItemCode.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType in ('Supplier','Both') and ItemCode='" + TxtItemCode.Text + "' and Inspno='" + TxtInspectionNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtItemCode.Text == "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType='Supplier' and Inspno='" + TxtInspectionNo.Text + "' and Grnno='" + TxtGrnNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        //else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        //{
                        //    SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and InspNo='" + TxtInspectionNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct SuppCode,PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and Inspno='" + TxtInspectionNo.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Grnno='" + TxtGrnNo.Text + "' and b.PartyType='Supplier' and LocationCode = '" + TxtLocationCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "Supplier", "SuppCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text == "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text == "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and Grnno='" + TxtGrnNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text != "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and SuppCode='" + TxtSupplierCode.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text == "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and Inspno='" + TxtInspectionNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text != "" && TxtInspectionNo.Text == "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and SuppCode='" + TxtSupplierCode.Text + "' and Grnno='" + TxtGrnNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text != "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and Inspno='" + TxtInspectionNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text == "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and Inspno='" + TxtInspectionNo.Text + "' and Grnno='" + TxtGrnNo.Text + "' and LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        //else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        //{
                        //    SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and InspNo='" + TxtInspectionNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text != "" && TxtInspectionNo.Text != "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,ItemName from TBL_SUPPINSPHD a,tbl_itemhd b where a.ItemCode=b.ItemCode and Inspno='" + TxtInspectionNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and Grnno='" + TxtGrnNo.Text + "' and  LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "Item", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        }
                        break;

                    case "InspNo":
                        if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "' and Grnno='" + TxtGrnNo.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text != "" && TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "'and Grnno='" + TxtGrnNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text == "" && TxtSupplierCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "'  and SuppCode='" + TxtSupplierCode.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "' and Grnno='" + TxtGrnNo.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        //else if (TxtLocationCode.Text != "" && TxtSupplierCode.Text == "" && TxtItemCode.Text != "" && TxtInspectionNo.Text != "")
                        //{
                        //    SW.SWComSearch("select distinct GRNNo,GrnDt from TBL_SUPPINSPHD where LocationCode = '" + TxtLocationCode.Text + "' and InspNo='" + TxtInspectionNo.Text + "' and SuppCode='" + TxtSupplierCode.Text + "' and A.Accyear = '" + MdlAuto.StrAccYear + "' ", "GRNSupp", "GRNNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}

                        else if (TxtLocationCode.Text != "" && TxtGrnNo.Text != "" && TxtSupplierCode.Text != "" && TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct InspNo,InspDt from TBL_SUPPINSPHD  where LocationCode = '" + TxtLocationCode.Text + "'and SuppCode='" + TxtSupplierCode.Text + "' and ItemCode='" + TxtItemCode.Text + "' and Accyear = '" + MdlAuto.StrAccYear + "' ", "InspNo", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
        #endregion

        #region Show Record
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "GRNSupp":
                        TxtGrnNo.Text = FrmView.listvar;
                        break;

                    case "InspNo":
                        TxtInspectionNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        break;

                    case "Supplier":
                        TxtSupplierCode.Text = FrmView.listvar;
                        TxtSupplierName.Text = FrmView.ListSubVar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        #endregion

        #region LocationCode Events
        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            // SW.VisibleF1Hlp(label3, lblHelp, 0);
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            //lblHelp.Visible = false;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                FrmV.Show(this);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        #endregion

        #region ItemCode Events
        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;

                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
               #endregion

        #region GrnNo Events
        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("GRNSupp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("GRNSupp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.Handled = true;

                        MessageBox.Show("Select Location Code", SW.strCompanyName);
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

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("GRNSupp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;

                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        #endregion

        #region InspNo Events
        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("InspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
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

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        #endregion

        #region supplier Code Events
        private void TxtSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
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

        private void TxtSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;

                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InspSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        #endregion

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Cols.Count = 14;
            //c1FlexGrid1.Rows.Count = 1;
            dt.Rows.Clear();
            dt = BL.SelectInspsumm(TxtLocationCode.Text,TxtInspectionNo.Text,TxtGrnNo.Text,TxtItemCode.Text,TxtSupplierCode.Text,TxtFrom.Text,TxtTo.Text,"","","");
            if (dt.Rows.Count > 0)
            {
                c1FlexGrid1.DataSource = dt;
            }
            //SW.SWRowHeaderNocomp(c1FlexGrid1);
            c1FlexGrid1.AutoSizeCols();
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            dt.Rows.Clear();
            SW.SWCntrlsClear(this);
            CmbPrint.SelectedIndex = 1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGrid1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGrid1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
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

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSupplierName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
    }
}
