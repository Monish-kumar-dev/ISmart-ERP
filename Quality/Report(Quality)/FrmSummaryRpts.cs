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
    public partial class FrmSummaryRpts : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet DS = new DataSet();
        DataTable dt = new DataTable();
        DataTable DtScinsp = new DataTable();
        DataTable DtSuppInsp = new DataTable();
        DataTable DtMrSumm = new DataTable();
        DataTable dtL2 = new DataTable();

        [BrowsableAttribute(false)]
        public override bool AutoSize { get; set; }

        public FrmSummaryRpts()
        {
            InitializeComponent();
        }

        private void FrmRecInspRpt_Load(object sender, EventArgs e)
        {
       
            CmbPrint.Visible = false;
            CmbPrint.SelectedIndex = 1;
            CmbType.SelectedIndex = 1;
            EnterLeave();
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

            }
        }

        #region CallSearch
        public void Callsearch(string _strOpt)
        {
            try
            {
                if (CmbType.Text == "SubContractor Inspection")
                {
                    switch (_strOpt)
                    {

                        case "GRNSupp":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {

                                string str = "select distinct a.GRNNo,a.GrnDt From Tbl_SCInspHD a, ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }


                                SW.SWComSearch(str, "GRNSupp", "a.GRNNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                           
                            break;

                        case "Supplier":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str1 = "select distinct a.SCCode,b.PartyName from Tbl_SCInspHD a,Tbl_VendorHd b,ViwItemAllDetails c where a.SCCode=b.PartyCode and a.ProdCode=c.ItemCode and b.PartyType in ('SubContractor','Both') and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                            if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }

                            if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                            if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str1, "Supplier", "a.SCCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            
                            }
                              else
                              {
                                  MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                  TxtLocationCode.Focus();
                              }


                            break;

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Item":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str2 = "select distinct a.ProdCode,b.ItemName,b.CustomerPartNo from Tbl_SCInspHD a,ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str2, "Item", "a.ProdCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "InspNo":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str3 = "select distinct a.InspNo,a.InspDt from Tbl_SCInspHD a,ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str3, "InspNo", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;
                        case "Main":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str5 = "select distinct b.MainGroup,c.MainGroupName from Tbl_SCInspHD a,ViwItemAllDetails b,Tbl_MainGroup c where a.ProdCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str5, "Main", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            
                               
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Sub":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select distinct b.SubGroup,c.SubGroupName from Tbl_SCInspHD a,ViwItemAllDetails b,Tbl_ItemSubGroup c where a.ProdCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "Sub", "b.SubGroup", "c.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                                return;
                            }

                            break;
                        case "JC":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                SW.SWComSearch("select JcNo,FromDate,ToDate from Tbl_JcCalendar where AccYear = '" + MdlAuto.StrAccYear + "' ", "JC", "JcNo", "FromDate", this, "", "Jc No", "From Date", "Asc", "ToDate", "T Date", "", "", "", "", "", "", "", "", "", 0, "");
                          
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }
                            break;

                    }
                }
                else if (CmbType.Text == "Production Inspection")
                {

                    switch (_strOpt)
                    {

                        case "GRNSupp":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {

                                string str = "select distinct a.GRNNo,a.GrnDt From Tbl_SCInspHD a, ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }


                                SW.SWComSearch(str, "GRNSupp", "a.GRNNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;

                        case "Supplier":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str1 = "select distinct a.SCCode,b.PartyName from Tbl_SCInspHD a,Tbl_VendorHd b,ViwItemAllDetails c where a.SCCode=b.PartyCode and a.ProdCode=c.ItemCode and b.PartyType in ('SubContractor','Both') and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str1, "Supplier", "a.SCCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Item":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str2 = "select distinct a.ProdCode,b.ItemName,b.CustomerPartNo from Tbl_SCInspHD a,ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str2, "Item", "a.ProdCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "InspNo":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str3 = "select distinct a.InspNo,a.InspDt from Tbl_SCInspHD a,ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str3, "InspNo", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;
                        case "Main":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str5 = "select distinct b.MainGroup,c.MainGroupName from Tbl_SCInspHD a,ViwItemAllDetails b,Tbl_MainGroup c where a.ProdCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str5, "Main", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Sub":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select distinct b.SubGroup,c.SubGroupName from Tbl_SCInspHD a,ViwItemAllDetails b,Tbl_ItemSubGroup c where a.ProdCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "Sub", "b.SubGroup", "c.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                                return;
                            }

                            break;
                        case "JC":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                SW.SWComSearch("select JcNo,FromDate,ToDate from Tbl_JcCalendar where AccYear = '" + MdlAuto.StrAccYear + "' ", "JC", "JcNo", "FromDate", this, "", "Jc No", "From Date", "Asc", "ToDate", "T Date", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }
                            break;

                    }
                }
                else if (CmbType.Text == "Supplier Inspection")
                {
                    switch (_strOpt)
                    {
                        case "GRNSupp":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {

                                string str = "select distinct a.GRNNo,a.GrnDt from TBL_SUPPINSPHD a,ViwItemAllDetails b where a.ItemCode=b.ItemCode  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.SuppCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }


                                SW.SWComSearch(str, "GRNSupp", "a.GRNNo", "a.GrnDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Supplier":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str1 = "select distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b,ViwItemAllDetails c where a.SuppCode=b.PartyCode and a.ItemCode=c.ItemCode  and b.PartyType in ('Supplier','Both')  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.GRNNo=" + "'" + TxtGrnNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str1 = str1 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str1, "Supplier", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }
                            break;

                        case "Location":
                            SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Item":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str2 = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_SUPPINSPHD a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.GRNNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.SuppCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str2, "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                           
                            break;

                        case "InspNo":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str3 = "select distinct a.InspNo,a.InspDt from TBL_SUPPINSPHD a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.GRNNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.SuppCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str3, "InspNo", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }
                            break;

                        case "Main":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str5 = "select distinct b.MainGroup,c.MainGroupName from TBL_SUPPINSPHD a,ViwItemAllDetails b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.SuppCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str5, "Main", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Sub":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select distinct b.SubGroup,c.SubGroupName from TBL_SUPPINSPHD a,ViwItemAllDetails b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.SuppCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "Sub", "b.SubGroup", "c.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;
                        case "JC":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                SW.SWComSearch("select JcNo,FromDate,ToDate from Tbl_JcCalendar where AccYear = '" + MdlAuto.StrAccYear + "' ", "JC", "JcNo", "FromDate", this, "", "Jc No", "From Date", "Asc", "ToDate", "T Date", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }
                            break;




                    }
                }
                else if (CmbType.Text == "Material Return")
                {
                    switch (_strOpt)
                    {
                        case "JobCardNo":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b,ViwItemAllDetails c where b.ReturnNo=a.ReturnNo and a.ItemCode=c.ItemCode and b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode = '" + TxtLocationCode.Text + "' and b.ReturnDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.ReturnNo=" + "'" + TxtGrnNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.IssueNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "where", "JobCardNo", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }




                            break;

                        case "ItemCode":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "Select DISTINCT a.ItemCode,c.ItemName,c.CustomerPartNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b,ViwItemAllDetails c where b.ReturnNo=a.ReturnNo and a.ItemCode=c.ItemCode and b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode = '" + TxtLocationCode.Text + "' and b.ReturnDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.ReturnNo=" + "'" + TxtGrnNo.Text + "'";
                                }

                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + " a.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.IssueNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text !="")
                                {
                                    str4 = str4 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;

                        case "IssueNo":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "Select DISTINCT b.IssueNo,b.IssueDt from Tbl_MatReturnDt a,Tbl_MatReturnHd b,ViwItemAllDetails c where b.ReturnNo=a.ReturnNo and a.ItemCode=c.ItemCode and b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode = '" + TxtLocationCode.Text + "' and b.ReturnDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.ReturnNo=" + "'" + TxtGrnNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + " a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "IssueNo", "b.IssueNo", "b.IssueDt", this, "where", "Issue Code", "Issue Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }                           
                            break;

                        case "MRNNo":


                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "Select DISTINCT a.ReturnNo,b.ReturnDt from Tbl_MatReturnDt a,Tbl_MatReturnHd b,ViwItemAllDetails c where b.ReturnNo=a.ReturnNo and a.ItemCode=c.ItemCode and b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode = '" + TxtLocationCode.Text + "' and b.ReturnDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.IssueNo=" + "'" + TxtInspectionNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + " a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "MRNNo", "a.ReturnNo", "b.ReturnDt", this, "where", "Return No", "Return Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }                           
                        
                            break;

                        case "Location":
                            SW.SWComSearch("select DISTINCT LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Main":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str5 = "select distinct c.MainGroup,d.MainGroupName from Tbl_MatReturnDt a,Tbl_MatReturnHd b,ViwItemAllDetails c,Tbl_MainGroup d where  b.ReturnNo=a.ReturnNo and a.ItemCode=c.ItemCode and c.MainGroup=d.MainGroupCode  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode = '" + TxtLocationCode.Text + "' and b.ReturnDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "b.ReturnNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "b.IssueNo=" + "'" + TxtInspectionNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + " a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str5, "Main", "c.MainGroup", "d.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Sub":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select DISTINCT c.SubGroup,d.SubGroupName from Tbl_MatReturnDt a,Tbl_MatReturnHd b,ViwItemAllDetails c,Tbl_ItemSubGroup d where  b.ReturnNo=a.ReturnNo and a.ItemCode=c.ItemCode and c.SubGroup=d.SubGroupCode   and b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode = '" + TxtLocationCode.Text + "' and b.ReturnDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.ReturnNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.IssueNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "Sub", "c.SubGroup", "d.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;
                        case "JC":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                SW.SWComSearch("select JcNo,FromDate,ToDate from Tbl_JcCalendar where AccYear = '" + MdlAuto.StrAccYear + "' ", "JC", "JcNo", "FromDate", this, "", "Jc No", "From Date", "Asc", "ToDate", "T Date", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }
                            break;




                    }
                }
                else if (CmbType.Text == "Final Inspection")
                {
                    switch (_strOpt)
                    {

                        case "InspNo":


                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select DISTINCT a.InspNo,a.InspDt from Tbl_FinalInspHd a,Tbl_FinalInspJob c,ViwItemAllDetails b where a.InspNo=c.InspNo and a.PartNo=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + " a.PartNo=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "c.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "InspNo", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;



                        case "JobCard":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select  DISTINCT a.InspNo,c.JobCardNo from Tbl_FinalInspHd a,Tbl_FinalInspJob c,ViwItemAllDetails b where a.InspNo=c.InspNo and a.PartNo=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + " a.PartNo=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "JobCard", "a.InspNo", "c.JobCardNo", this, "where", "Inspection No", "Jobcard No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Location":
                            SW.SWComSearch("select DISTINCT LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "ItemCode":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select distinct a.PartNo,a.PartName,b.CustomerPartNo from Tbl_FinalInspHd a,Tbl_FinalInspJob c,ViwItemAllDetails b where a.InspNo=c.InspNo and a.PartNo=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + " c.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "ItemCode", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;


                        case "Main":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str5 = "select DISTINCT c.MainGroup,d.MainGroupName from Tbl_FinalInspHd a,Tbl_FinalInspJob b,ViwItemAllDetails c,Tbl_MainGroup d where a.PartNo=c.ItemCode and c.MainGroup=d.MainGroupCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + " a.PartNo=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "b.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str5, "Main", "c.MainGroup", "d.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Sub":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select DISTINCT c.SubGroup,d.SubGroupName from Tbl_FinalInspHd a,Tbl_FinalInspJob b,ViwItemAllDetails c,Tbl_ItemSubGroup d where a.PartNo=c.ItemCode and c.SubGroup=d.SubGroupCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + " a.PartNo=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "b.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "Sub", "c.SubGroup", "d.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;
                        case "JC":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                SW.SWComSearch("select JcNo,FromDate,ToDate from Tbl_JcCalendar where AccYear = '" + MdlAuto.StrAccYear + "' ", "JC", "JcNo", "FromDate", this, "", "Jc No", "From Date", "Asc", "ToDate", "T Date", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }
                            break;


                    }
                }
                else if (CmbType.Text == "Inprocess Inspection")
                {
                    switch (_strOpt)
                    {

                        case "ProdNo":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {

                                string str = "select DISTINCT a.ProdNo,a.ProdDate From Tbl_InpInspHd a, ViwItemAllDetails b where a.PartCode=b.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str = str + "and" + " " + "a.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str = str + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str = str + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }


                                SW.SWComSearch(str, "ProdNo", "a.ProdNo", "a.ProdDate", this, "where", "Production No", "Production Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Item":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str2 = "select distinct a.PartCode,b.ItemName,b.CustomerPartNo from Tbl_InpInspHd a,ViwItemAllDetails b where a.PartCode=b.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                SW.SWComSearch(str2, "Item", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "InspNo":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str3 = "select distinct a.InspectionNo,a.InspectDate from Tbl_InpInspHd a,ViwItemAllDetails b where a.PartCode=b.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str3 = str3 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                SW.SWComSearch(str3, "InspNo", "a.InspectionNo", "a.InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;
                        case "Main":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str5 = "select distinct b.MainGroup,c.MainGroupName from Tbl_InpInspHd a,ViwItemAllDetails b,Tbl_MainGroup c where a.PartCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str5 = str5 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                SW.SWComSearch(str5, "Main", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "Sub":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select DISTINCT b.SubGroup,c.SubGroupName from Tbl_InpInspHd a,ViwItemAllDetails b,Tbl_ItemSubGroup c where a.PartCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str4 = str4 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "Sub", "b.SubGroup", "c.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                                return;
                            }

                            break;

                        case "JobCardNo":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                //string str2 = "select distinct a.JobCardNo,c.JobCardDate from Tbl_InpInspHd a,ViwItemAllDetails b,ViwJobCard c where a.PartCode=b.ItemCode and a.JobCardNo=c.JobCardNo and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                //string str2 = "select distinct a.JobCardNo,b.JobCardDate from(select distinct a.JobCardNo,a.AccYear,a.LocationCode,a.InspectDate,a.ProdNo,a.InspectionNo,c.MainGroup,c.SubGroup,a.PartCode,a.OperationCode from Tbl_InpInspHd a ,Tbl_InpInspDt b,ViwItemAllDetails c where a.InspectionNo=b.InspectionNo and a.PartCode=c.ItemCode )a left join ViwJobCard b on a.JobCardNo=b.JobCardNo and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                string str2 = "select DISTINCT a.JobCardNo from Tbl_InpInspHd a ,Tbl_InpInspDt b,ViwItemAllDetails c where a.InspectionNo=b.InspectionNo and a.PartCode=c.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                SW.SWComSearch(str2, "JobCardNo", "a.JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "RetItem":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                //string str2 = "select distinct a.JobCardNo,c.JobCardDate from Tbl_InpInspHd a,ViwItemAllDetails b,ViwJobCard c where a.PartCode=b.ItemCode and a.JobCardNo=c.JobCardNo and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                string str2 = "select DISTINCT a.OperationCode,a.OperationName from Tbl_InpInspHd a ,Tbl_InpInspDt b,ViwItemAllDetails c where a.InspectionNo=b.InspectionNo and a.PartCode=c.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                SW.SWComSearch(str2, "RetItem", "a.OperationCode", "a.OperationName", this, "where", "RetItem Code", "RetItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;
                        //case "JC":

                        //    if (TxtLocationCode.Text != "Press F1 For Choose")
                        //    {
                        //        SW.SWComSearch("select JcNo,FromDate,ToDate from Tbl_JcCalendar where AccYear = '" + MdlAuto.StrAccYear + "' ", "JC", "JcNo", "FromDate", this, "", "Jc No", "From Date", "Asc", "ToDate", "T Date", "", "", "", "", "", "", "", "", "", 0, "");

                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                        //        TxtLocationCode.Focus();
                        //    }
                        //    break;

                    }
                }

                else if (CmbType.Text == "StockTransferInspection")
                {
                    switch (_strOpt)
                    {

                        case "ProdNo":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {

                                string str = "select DISTINCT a.StockInwardNo,a.StockInwardDate From Tbl_StockTransferInspHD a, ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str = str + "and" + " " + "a.JobCardNo=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str = str + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str = str + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                

                                SW.SWComSearch(str, "ProdNo", "a.StockInwardNo", "a.StockInwardDate", this, "where", "Stock Inward No", "Stock Inward Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Item":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str2 = "select distinct a.ProdCode,b.ItemName,b.CustomerPartNo from Tbl_StockTransferInspHD a,ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }

                                SW.SWComSearch(str2, "Item", "a.ProdCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                        case "InspNo":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str3 = "select distinct a.InspNo,a.InspDt from Tbl_StockTransferInspHD a,ViwItemAllDetails b where a.ProdCode=b.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str3 = str3 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }

                                SW.SWComSearch(str3, "InspNo", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;
                        

                        case "JobCardNo":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                //string str2 = "select distinct a.JobCardNo,c.JobCardDate from Tbl_InpInspHd a,ViwItemAllDetails b,ViwJobCard c where a.PartCode=b.ItemCode and a.JobCardNo=c.JobCardNo and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                //string str2 = "select distinct a.JobCardNo,b.JobCardDate from(select distinct a.JobCardNo,a.AccYear,a.LocationCode,a.InspectDate,a.ProdNo,a.InspectionNo,c.MainGroup,c.SubGroup,a.PartCode,a.OperationCode from Tbl_InpInspHd a ,Tbl_InpInspDt b,ViwItemAllDetails c where a.InspectionNo=b.InspectionNo and a.PartCode=c.ItemCode )a left join ViwJobCard b on a.JobCardNo=b.JobCardNo and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspectDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                string str2 = "select DISTINCT a.JobCardNo from Tbl_StockTransferInspHD a ,Tbl_StockInspDt b,ViwItemAllDetails c where  a.InspNo=b.InspNo and a.ProdCode=c.ItemCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "c.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "c.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                
                                SW.SWComSearch(str2, "JobCardNo", "a.JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                                   

                    }
                }

                else if (CmbType.Text == "SalesReturnInspection")
                {
                    switch (_strOpt)
                    {

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                        case "Main":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str5 = "select distinct b.MainGroup,c.MainGroupName from SalesReturnInspHd a,ViwItemAllDetails b,Tbl_MainGroup c where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.Grnno=" + "'" + TxtGrnNo.Text + "'";
                                }
                                if (TxtSupplierCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str5 = str5 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str5 = str5 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str5, "Main", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;
                        case "Sub":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str4 = "select distinct b.SubGroup,c.SubGroupName from SalesReturnInspHd a,ViwItemAllDetails b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str4 = str4 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str4 = str4 + "and" + " " + "a.InspectionNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str4 = str4 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                SW.SWComSearch(str4, "Sub", "b.SubGroup", "c.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                                return;
                            }

                            break;
                        case "InspNo":
                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str3 = "select distinct a.InspNo,a.InspDt from SalesReturnInspHd a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str3 = str3 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtItemCode.Text != "Press F1 For Choose")
                                {
                                    str3 = str3 + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                if (TxtRetItemCode.Text != "")
                                {
                                    str3 = str3 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                SW.SWComSearch(str3, "InspNo", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }


                            break;
                        case "Item":

                            if (TxtLocationCode.Text != "Press F1 For Choose")
                            {
                                string str2 = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from SalesReturnInspHd a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "' and a.InspDt  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                                if (TxtGrnNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.ProdNo=" + "'" + TxtGrnNo.Text + "'";
                                }
                                //if (TxtSupplierCode.Text != "Press F1 For Choose")
                                //{
                                //    str2 = str2 + "and" + " " + "a.SCCode=" + "'" + TxtSupplierCode.Text + "'";
                                //}
                                if (TxtInspectionNo.Text != "Press F1 For Choose")
                                {
                                    str2 = str2 + "and" + " " + "a.InspNo=" + "'" + TxtInspectionNo.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                //if (TxtJobCardNo.Text != "")
                                //{
                                //    str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                //}
                                //if (TxtRetItemCode.Text != "")
                                //{
                                //    str2 = str2 + "and" + " " + "a.OperationCode=" + "'" + TxtRetItemCode.Text + "'";
                                //}
                                SW.SWComSearch(str2, "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                MessageBox.Show("Location Should Not be Empty", SW.strCompanyName);
                                TxtLocationCode.Focus();
                            }

                            break;

                    }

              
                 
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
                if (CmbType.Text == "SubContractor Inspection")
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
                        case "Main":                            
                            TxtMainGroupCode.Text = FrmView.listvar;
                            TxtMainGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Sub":
                            
                            TxtSubGroupCode.Text = FrmView.listvar;
                            TxtSubGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "JC":
                            
                            TxtJc.Text = FrmView.listvar;
                            TxtFrom.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            TxtTo.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                            break;
                    }
                }
                else if (CmbType.Text == "Production Inspection")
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
                        case "Main":
                            TxtMainGroupCode.Text = FrmView.listvar;
                            TxtMainGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Sub":

                            TxtSubGroupCode.Text = FrmView.listvar;
                            TxtSubGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "JC":

                            TxtJc.Text = FrmView.listvar;
                            TxtFrom.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            TxtTo.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                            break;
                    }
                }
                else if (CmbType.Text == "Supplier Inspection")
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
                        case "Main":
                            TxtMainGroupCode.Text = FrmView.listvar;
                            TxtMainGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Sub":

                            TxtSubGroupCode.Text = FrmView.listvar;
                            TxtSubGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "JC":

                            TxtJc.Text = FrmView.listvar;
                            TxtFrom.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            TxtTo.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                            break;
                    }
                }
                else if (CmbType.Text == "Material Return")
                {
                    switch (SWOT_MFG.MdlAuto.Tmpfield)
                    {

                        case "JobCardNo":
                            TxtSupplierCode.Text = FrmView.listvar;
                            break;

                        case "ItemCode":
                            TxtItemName.Text = FrmView.ListSubVar;
                            TxtItemCode.Text = FrmView.listvar;
                            break;

                        case "IssueNo":
                            TxtInspectionNo.Text = FrmView.listvar;
                            break;

                        case "Location":
                            TxtLocationCode.Text = FrmView.listvar;
                            TxtLocationName.Text = FrmView.ListSubVar;
                            String year = SW.AccountYear().Substring(5, 4);
                            TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            break;

                        case "MRNNo":
                            TxtGrnNo.Text = FrmView.listvar;
                            break;
                        case "Main":
                            TxtMainGroupCode.Text = FrmView.listvar;
                            TxtMainGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Sub":

                            TxtSubGroupCode.Text = FrmView.listvar;
                            TxtSubGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "JC":
                            TxtJc.Text = FrmView.listvar;
                            TxtFrom.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            TxtTo.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                            break;
                    }
                }
                else if (CmbType.Text == "Final Inspection")
                {
                    switch (SWOT_MFG.MdlAuto.Tmpfield)
                    {
                        case "JobCard":
                            TxtSupplierCode.Text = FrmView.ListSubVar;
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

                        case "ItemCode":
                            TxtItemCode.Text = FrmView.listvar;
                            TxtItemName.Text = FrmView.ListSubVar;
                            break;
                        case "Main":
                            TxtMainGroupCode.Text = FrmView.listvar;
                            TxtMainGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Sub":

                            TxtSubGroupCode.Text = FrmView.listvar;
                            TxtSubGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "JC":

                            TxtJc.Text = FrmView.listvar;
                            TxtFrom.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            TxtTo.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                            break;
                    }
             

                }
                else if (CmbType.Text == "Inprocess Inspection")
                {
                    switch (SWOT_MFG.MdlAuto.Tmpfield)
                    {
                        case "Location":
                            TxtLocationCode.Text = FrmView.listvar;
                            TxtLocationName.Text = FrmView.ListSubVar;
                            String year = SW.AccountYear().Substring(5, 4);
                            TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            break;
                        case "Main":
                            TxtMainGroupCode.Text = FrmView.listvar;
                            TxtMainGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Sub":

                            TxtSubGroupCode.Text = FrmView.listvar;
                            TxtSubGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "InspNo":
                            TxtInspectionNo.Text = FrmView.listvar;

                            break;
                        case "Item":
                            TxtItemCode.Text = FrmView.listvar;
                            TxtItemName.Text = FrmView.ListSubVar;
                            break;
                       
                    }
                }

                else if (CmbType.Text == "StockTransferInspection")
                {
                    switch (SWOT_MFG.MdlAuto.Tmpfield)
                    {
                        case "Location":
                            TxtLocationCode.Text = FrmView.listvar;
                            TxtLocationName.Text = FrmView.ListSubVar;
                            String year = SW.AccountYear().Substring(5, 4);
                            TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            break;

                        case "Inspection":
                            TxtInspectionNo.Text = FrmView.listvar;
                            break;
                        case "Item":
                            TxtItemCode.Text = FrmView.listvar;
                            TxtItemName.Text = FrmView.ListSubVar;
                            break;
                        case "JobCardNo":
                            TxtJobCardNo.Text = FrmView.listvar;
                            break;

                    }

                }
                else if (CmbType.Text == "SalesReturnInspection")
                {
                    switch (SWOT_MFG.MdlAuto.Tmpfield)
                    {
                        case "Location":
                            TxtLocationCode.Text = FrmView.listvar;
                            TxtLocationName.Text = FrmView.ListSubVar;
                            String year = SW.AccountYear().Substring(5, 4);
                            TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            break;
                        case "Main":
                            TxtMainGroupCode.Text = FrmView.listvar;
                            TxtMainGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Sub":

                            TxtSubGroupCode.Text = FrmView.listvar;
                            TxtSubGroupName.Text = FrmView.ListSubVar;
                            break;
                        case "Inspection":
                            TxtInspectionNo.Text = FrmView.listvar;
                            break;
                        case "Item":
                            TxtItemCode.Text = FrmView.listvar;
                            TxtItemName.Text = FrmView.ListSubVar;
                            break;
                      

                    }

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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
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
                    if (CmbType.Text == "SubContractor Inspection")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Production Inspection")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Supplier Inspection")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Material Return")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Final Inspection")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Inprocess Inspection")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "SalesReturnInspection")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "StockTransferInspection")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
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
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "StockTransferInspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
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
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;

                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "StockTransferInspection")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    TxtItemName.Clear();
                    TxtItemCode.Clear();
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
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (CmbType.Text == "SubContractor Inspection")
                    {
                        Callsearch("GRNSupp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Production Inspection")
                    {
                        Callsearch("GRNSupp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Supplier Inspection")
                    {
                        Callsearch("GRNSupp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }

                    else if (CmbType.Text == "Material Return")
                    {
                        Callsearch("MRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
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
                    if (TxtLocationCode.Text != "Press F1 For Choose")
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("GRNSupp");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("GRNSupp");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("GRNSupp");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }

                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("MRNNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.Handled = true;
                        TxtGrnNo.Clear();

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
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("GRNSupp");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("GRNSupp");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("GRNSupp");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("MRNNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    TxtGrnNo.Clear();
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
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (CmbType.Text == "SubContractor Inspection")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Production Inspection")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Supplier Inspection")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Material Return")
                    {
                        Callsearch("IssueNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Final Inspection")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Inprocess Inspection")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "SalesReturnInspection")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "StockTransferInspection")
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }

                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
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
                    if (TxtLocationCode.Text != "Press F1 For Choose")
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("IssueNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }


                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "StockTransferInspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.Handled = true;
                        TxtInspectionNo.Clear();
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
                        TxtLocationCode.Focus();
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
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("IssueNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "StockTransferInspection")
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    TxtInspectionNo.Clear();
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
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
                    if (TxtLocationCode.Text != "Press F1 For Choose")
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.Handled = true;
                        TxtSupplierCode.Clear();
                        TxtSupplierName.Clear();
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
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    TxtSupplierName.Clear();
                    TxtSupplierCode.Clear();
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
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (CmbType.Text == "SubContractor Inspection")
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Production Inspection")
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Supplier Inspection")
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Material Return")
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "Final Inspection")
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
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

            if (CmbType.Text == "SubContractor Inspection")
            {
               
                Emp();
                SubLoadReport();
                Emp1();
            }
            else if (CmbType.Text == "Production Inspection")
            {
                Emp();
                ProductionLoadReport();
                Emp1();
            }
            else if (CmbType.Text == "Supplier Inspection")
            {
                //DtSuppInsp.Rows.Clear();
                //DtSuppInsp = BL.SelectInspsumm(TxtLocationCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, TxtItemCode.Text, TxtSupplierCode.Text, TxtFrom.Text, TxtTo.Text);
                //if (DtSuppInsp.Rows.Count > 0)
                //{
                //    c1FlexGrid1.DataSource = DtSuppInsp;
                //}
                //for (int c = 8; c < c1FlexGrid1.Cols.Count; c++)
                //{
                //    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                //    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //}
                Emp();
                SupLoadReport();
                Emp1();
            }
            else if (CmbType.Text == "Material Return")
            {
                //DtMrSumm.Rows.Clear();
                //DtMrSumm = BL.SelectMatRetSum(TxtLocationCode.Text, TxtSupplierCode.Text, TxtItemCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), MdlAuto.StrAccYear, "BtnProcess");
                //if (DtMrSumm.Rows.Count > 0)
                //{
                //    c1FlexGrid1.DataSource = DtMrSumm;
                //}
                //c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 5, "IssueQty");
                //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 6, "ReturnQty");
                Emp();
                LoadReport();
                Emp1();
            }
            else if (CmbType.Text == "Final Inspection")
            {
                dtL2 = BL.SelectFinalInspsumm(TxtLocationCode.Text, TxtInspectionNo.Text, TxtSupplierCode.Text, TxtItemCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), MdlAuto.StrAccYear, "BtnProcess");
                if (dtL2.Rows.Count > 0)
                {
                    c1FlexGrid1.DataSource = dtL2;


                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 4, "TotalQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 5, "AcceptedQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 6, "RejQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 7, "RwQty");
                    c1FlexGrid1.AutoSizeCols();
                }
            }
            else if (CmbType.Text == "Inprocess Inspection")
            {
                //DtMrSumm.Rows.Clear();
                //DtMrSumm = BL.SelectMatRetSum(TxtLocationCode.Text, TxtSupplierCode.Text, TxtItemCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), MdlAuto.StrAccYear, "BtnProcess");
                //if (DtMrSumm.Rows.Count > 0)
                //{
                //    c1FlexGrid1.DataSource = DtMrSumm;
                //}
                //c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 5, "IssueQty");
                //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 6, "ReturnQty");
                Emp();
                LoadReportInprocessInspection();
                Emp1();
            }
            else if (CmbType.Text == "SalesReturnInspection")
            {
                Emp();
                LoadReportSalesReturnInspection();
                Emp1();
            }
            else if (CmbType.Text == "StockTransferInspection")
            {
                Emp();
                LoadReportStockTransferInspection();
                Emp1();
            }
      
        }

        #region Material Return Inspection
        public void LoadReport()
        {
            try
            {
                c1FlexGrid1.Cols.Count = 14;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1[0, 1] = "JobCard No";
                c1FlexGrid1[0, 2] = "Product Code";
                c1FlexGrid1[0, 3] = "Product Name";
                c1FlexGrid1[0, 4] = "Customer PartNo";
                c1FlexGrid1[0, 5] = "Item Code";
                c1FlexGrid1[0, 6] = "Item Name";
                c1FlexGrid1[0, 7] = "Customer PartNo";
                c1FlexGrid1[0, 8] = "Issue Qty";
                 c1FlexGrid1[0, 9] = "Return Qty";
                 c1FlexGrid1[0, 10] = "Return Percent";
                c1FlexGrid1[0, 11] = "UOM";
                 c1FlexGrid1[0,12] = "Return Type";
                 c1FlexGrid1[0, 13] = "Reason";

                 c1FlexGrid1.Cols[0].Width = 50;
                 c1FlexGrid1.Cols[1].Width = 200;
                 c1FlexGrid1.Cols[2].Width = 150;
                 c1FlexGrid1.Cols[3].Width = 200;
                 c1FlexGrid1.Cols[4].Width = 150;
                 c1FlexGrid1.Cols[5].Width = 150;
                 c1FlexGrid1.Cols[6].Width = 200;
                 c1FlexGrid1.Cols[7].Width = 150;
                 c1FlexGrid1.Cols[8].Width = 100;
                 c1FlexGrid1.Cols[9].Width = 100;
                 c1FlexGrid1.Cols[10].Width = 100;
                 c1FlexGrid1.Cols[11].Width = 100;
                 c1FlexGrid1.Cols[12].Width = 100;
                 c1FlexGrid1.Cols[13].Width = 300;
                

                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
              
                dt = BL.SelectMatRetSum(TxtLocationCode.Text, TxtSupplierCode.Text, TxtItemCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text,TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear,TxtMainGroupCode.Text,TxtSubGroupCode.Text, "BtnProcess");
             
                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i, 1] = dt.Rows[i - 1]["JobCardNo"].ToString();
                        c1FlexGrid1[i, 2] = dt.Rows[i - 1]["ProductCode"].ToString();
                        c1FlexGrid1[i, 3] = dt.Rows[i - 1]["ProductName"].ToString();
                        c1FlexGrid1[i, 4] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode",dt.Rows[i - 1]["ProductCode"].ToString());
                        c1FlexGrid1[i, 5] = dt.Rows[i - 1]["ItemCode"].ToString();
                        c1FlexGrid1[i, 6] = dt.Rows[i - 1]["ItemName"].ToString();
                        c1FlexGrid1[i, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i - 1]["ItemCode"].ToString());
                        c1FlexGrid1[i, 8] = dt.Rows[i - 1]["IssueQty"].ToString();
                        c1FlexGrid1[i, 9] = dt.Rows[i - 1]["ReturnQty"].ToString();
                        if (Convert.ToDouble(dt.Rows[i - 1]["IssueQty"]) > 0)
                        {
                            if (Convert.ToDouble(dt.Rows[i - 1]["ReturnQty"]) > 0)
                            {
                                c1FlexGrid1[i, 10] = ((Convert.ToDouble(dt.Rows[i - 1]["ReturnQty"])) / (Convert.ToDouble(dt.Rows[i - 1]["IssueQty"])) * 100).ToString("F2");
                            }
                        }

                        c1FlexGrid1[i, 11] = dt.Rows[i - 1]["UOM"].ToString();
                        c1FlexGrid1[i, 12] = dt.Rows[i - 1]["ReturnType"].ToString();
                        c1FlexGrid1[i, 13] = dt.Rows[i - 1]["Reason"].ToString();
                

                    }


                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 8, "IssueQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 9, "ReturnQty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion

        #region SubContractor Inspection
        public void SubLoadReport()
        {

          
            try
            {
                c1FlexGrid1.Cols.Count = 18;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1[0, 0] = "Sl.No.";
                c1FlexGrid1[0, 1] = "Inspection No";
                c1FlexGrid1[0, 2] = "Inspection Date";
                c1FlexGrid1[0, 3] = "GRN No";
                c1FlexGrid1[0, 4] = "GRN Date";
                c1FlexGrid1[0, 5] = "SC DcNo/SC DcDate";
                c1FlexGrid1[0, 6] = "Bill No/Bill Date";
                c1FlexGrid1[0, 7] = "Subcontractor Code";
                c1FlexGrid1[0, 8] = "Subcontractor Name";
                c1FlexGrid1[0, 9] = "Item Code";
                c1FlexGrid1[0, 10] = "Customer PartNo";
                c1FlexGrid1[0, 11] = "Item Name";
                c1FlexGrid1[0, 12] = "Received Qty";
                c1FlexGrid1[0, 13] = "Accepted Qty";
                c1FlexGrid1[0, 14] = "Conditional AccQty";
                c1FlexGrid1[0, 15] = "Rejected Qty";
                c1FlexGrid1[0, 16] = "Rework Qty";
                c1FlexGrid1[0, 17] = "Return Percent";

                 c1FlexGrid1.Cols[0].Width = 50;
                 c1FlexGrid1.Cols[1].Width = 200;
                 c1FlexGrid1.Cols[2].Width = 150;
                 c1FlexGrid1.Cols[3].Width = 200;
                 c1FlexGrid1.Cols[4].Width = 150;
                 c1FlexGrid1.Cols[5].Width = 150;
                 c1FlexGrid1.Cols[6].Width = 200;
                 c1FlexGrid1.Cols[7].Width = 100;
                 c1FlexGrid1.Cols[8].Width = 200;
                 c1FlexGrid1.Cols[9].Width = 100;
                 c1FlexGrid1.Cols[10].Width = 100;
                 c1FlexGrid1.Cols[11].Width = 100;
                 c1FlexGrid1.Cols[12].Width = 100;
                 c1FlexGrid1.Cols[13].Width = 100;
                 c1FlexGrid1.Cols[14].Width = 100;
                 c1FlexGrid1.Cols[15].Width = 100;
                 c1FlexGrid1.Cols[16].Width = 100;
                 c1FlexGrid1.Cols[17].Width = 100;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = BL.SelectSubInsp(TxtLocationCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, TxtItemCode.Text, TxtSupplierCode.Text, TxtFrom.Text, TxtTo.Text,MdlAuto.StrAccYear,TxtMainGroupCode.Text,TxtSubGroupCode.Text);
         
                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i, 1] = dt.Rows[i - 1]["InspectionNo"].ToString();
                        c1FlexGrid1[i, 2] = Convert.ToDateTime( dt.Rows[i - 1]["InspectionDate"]).ToString("dd/MM/yyyy");
                        c1FlexGrid1[i, 3] = dt.Rows[i - 1]["GRNNo"].ToString();
                        c1FlexGrid1[i, 4] = Convert.ToDateTime(dt.Rows[i - 1]["GRNDate"]).ToString("dd/MM/yyyy");
                        String DcDate;
                        DcDate = Convert.ToString(dt.Rows[i - 1]["SCDcDate"]);
                        if (DcDate.ToString() == "")
                        {
                            c1FlexGrid1[i, 5] = dt.Rows[i - 1]["SCDcNo"].ToString();
                        }
                        else
                        {

                            c1FlexGrid1[i, 5] = dt.Rows[i - 1]["SCDcNo"].ToString() + "-" + Convert.ToDateTime(DcDate).ToString("dd/MM/yyyy");
                        }
                        String BillDate;
                        BillDate = Convert.ToString(dt.Rows[i - 1]["BillDate"]);
                        if (BillDate.ToString() == "")
                        {
                            c1FlexGrid1[i, 6] = dt.Rows[i - 1]["BillNo"].ToString();
                        }
                        else
                        {
                            c1FlexGrid1[i, 6] = dt.Rows[i - 1]["BillNo"].ToString() + "-" + Convert.ToDateTime(BillDate).ToString("dd/MM/yyyy");
                        }
                        c1FlexGrid1[i, 7] = dt.Rows[i - 1]["SupplierCode"].ToString();
                        c1FlexGrid1[i, 8] = dt.Rows[i - 1]["SupplierName"].ToString();
                        c1FlexGrid1[i, 9] = dt.Rows[i - 1]["ItemCode"].ToString();
                        c1FlexGrid1[i, 10] = dt.Rows[i - 1]["CustomerPartNo"].ToString();
                        c1FlexGrid1[i, 11] = dt.Rows[i - 1]["ItemName"].ToString();
                        c1FlexGrid1[i, 12] = dt.Rows[i - 1]["ReceivedQty"].ToString();
                        c1FlexGrid1[i, 13] = dt.Rows[i - 1]["AcceptedQty"].ToString();
                        c1FlexGrid1[i, 14] = dt.Rows[i - 1]["ConditionalAccQty"].ToString();
                        c1FlexGrid1[i, 15] = dt.Rows[i - 1]["RejectedQty"].ToString();
                        c1FlexGrid1[i, 16] = dt.Rows[i - 1]["ReworkQty"].ToString();


                        if (Convert.ToDouble(dt.Rows[i - 1]["RejectedQty"]) > 0)
                        {
                            if (Convert.ToDouble(dt.Rows[i - 1]["ReceivedQty"]) > 0)
                            {
                                c1FlexGrid1[i, 17] = ((Convert.ToDouble(dt.Rows[i - 1]["RejectedQty"])) / (Convert.ToDouble(dt.Rows[i - 1]["ReceivedQty"])) * 100).ToString("F2");
                            }
                            else
                            {
                                c1FlexGrid1[i, 17] = 0;
                            }
                        }
                        else
                        {
                            c1FlexGrid1[i, 17] = 0;
                        }

                    }

                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                    for (int c = 12; c < c1FlexGrid1.Cols.Count-1; c++)
                    {
                        c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion
        #region Production Inspection
        public void ProductionLoadReport()
        {


            try
            {
                c1FlexGrid1.Cols.Count = 16;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1[0, 0] = "Sl.No.";
                c1FlexGrid1[0, 1] = "Inspection No";
                c1FlexGrid1[0, 2] = "Inspection Date";
                c1FlexGrid1[0, 3] = "GRN No";
                c1FlexGrid1[0, 4] = "GRN Date";
                c1FlexGrid1[0, 5] = "Subcontractor Code";
                c1FlexGrid1[0, 6] = "Subcontractor Name";
                c1FlexGrid1[0, 7] = "Item Code";
                c1FlexGrid1[0, 8] = "Customer PartNo";
                c1FlexGrid1[0, 9] = "Item Name";
                c1FlexGrid1[0, 10] = "Received Qty";
                c1FlexGrid1[0, 11] = "Accepted Qty";
                c1FlexGrid1[0, 12] = "Conditional AccQty";
                c1FlexGrid1[0, 13] = "Rejected Qty";
                c1FlexGrid1[0, 14] = "Rework Qty";
                c1FlexGrid1[0, 15] = "Return Percent";

                c1FlexGrid1.Cols[0].Width = 50;
                c1FlexGrid1.Cols[1].Width = 200;
                c1FlexGrid1.Cols[2].Width = 150;
                c1FlexGrid1.Cols[3].Width = 200;
                c1FlexGrid1.Cols[4].Width = 150;
                c1FlexGrid1.Cols[5].Width = 150;
                c1FlexGrid1.Cols[6].Width = 200;
                c1FlexGrid1.Cols[7].Width = 100;
                c1FlexGrid1.Cols[8].Width = 200;
                c1FlexGrid1.Cols[9].Width = 100;
                c1FlexGrid1.Cols[10].Width = 100;
                c1FlexGrid1.Cols[11].Width = 100;
                c1FlexGrid1.Cols[12].Width = 100;
                c1FlexGrid1.Cols[13].Width = 100;
                c1FlexGrid1.Cols[14].Width = 100;
                c1FlexGrid1.Cols[15].Width = 100;
                //c1FlexGrid1.Cols[16].Width = 100;

                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = BL.SelectProductionInsp(TxtLocationCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, TxtItemCode.Text, TxtSupplierCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtMainGroupCode.Text, TxtSubGroupCode.Text);

                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i, 1] = dt.Rows[i - 1]["InspectionNo"].ToString();
                        c1FlexGrid1[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["InspectionDate"]).ToString("dd/MM/yyyy");
                        c1FlexGrid1[i, 3] = dt.Rows[i - 1]["GRNNo"].ToString();
                        c1FlexGrid1[i, 4] = Convert.ToDateTime(dt.Rows[i - 1]["GRNDate"]).ToString("dd/MM/yyyy");
                        //String DcDate;
                        //DcDate = Convert.ToString(dt.Rows[i - 1]["SCDcDate"]);
                        //if (DcDate.ToString() == "")
                        //{
                        //    c1FlexGrid1[i, 5] = dt.Rows[i - 1]["SCDcNo"].ToString();
                        //}
                        //else
                        //{

                        //    c1FlexGrid1[i, 5] = dt.Rows[i - 1]["SCDcNo"].ToString() + "-" + Convert.ToDateTime(DcDate).ToString("dd/MM/yyyy");
                        //}
                        //String BillDate;
                        //BillDate = Convert.ToString(dt.Rows[i - 1]["BillDate"]);
                        //if (BillDate.ToString() == "")
                        //{
                        //    c1FlexGrid1[i, 6] = dt.Rows[i - 1]["BillNo"].ToString();
                        //}
                        //else
                        //{
                        //    c1FlexGrid1[i, 6] = dt.Rows[i - 1]["BillNo"].ToString() + "-" + Convert.ToDateTime(BillDate).ToString("dd/MM/yyyy");
                        //}
                        c1FlexGrid1[i, 5] = dt.Rows[i - 1]["SupplierCode"].ToString();
                        c1FlexGrid1[i, 6] = dt.Rows[i - 1]["SupplierName"].ToString();
                        c1FlexGrid1[i, 7] = dt.Rows[i - 1]["ItemCode"].ToString();
                        c1FlexGrid1[i, 8] = dt.Rows[i - 1]["CustomerPartNo"].ToString();
                        c1FlexGrid1[i, 9] = dt.Rows[i - 1]["ItemName"].ToString();
                        c1FlexGrid1[i, 10] = dt.Rows[i - 1]["ReceivedQty"].ToString();
                        c1FlexGrid1[i, 11] = dt.Rows[i - 1]["AcceptedQty"].ToString();
                        c1FlexGrid1[i, 12] = dt.Rows[i - 1]["ConditionalAccQty"].ToString();
                        c1FlexGrid1[i, 13] = dt.Rows[i - 1]["RejectedQty"].ToString();
                        c1FlexGrid1[i, 14] = dt.Rows[i - 1]["ReworkQty"].ToString();


                        if (Convert.ToDouble(dt.Rows[i - 1]["RejectedQty"]) > 0)
                        {
                            if (Convert.ToDouble(dt.Rows[i - 1]["ReceivedQty"]) > 0)
                            {
                                c1FlexGrid1[i, 15] = ((Convert.ToDouble(dt.Rows[i - 1]["RejectedQty"])) / (Convert.ToDouble(dt.Rows[i - 1]["ReceivedQty"])) * 100).ToString("F2");
                            }
                            else
                            {
                                c1FlexGrid1[i, 15] = 0;
                            }
                        }
                        else
                        {
                            c1FlexGrid1[i, 15] = 0;
                        }

                    }

                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                    for (int c = 10; c < c1FlexGrid1.Cols.Count - 1; c++)
                    {
                        c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion

        #region
        public void LoadReportStockTransferInspection()
        {
            try
            {
                c1FlexGrid1.Cols.Count = 13;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1[0, 0] = "SL No";
                c1FlexGrid1[0, 1] = "Inspection No";
                c1FlexGrid1[0, 2] = "Inspect Date";
                c1FlexGrid1[0, 3] = "Stock Inward No";
                c1FlexGrid1[0, 4] = "Stock Inward Date";
                c1FlexGrid1[0, 5] = "Item Code";
                c1FlexGrid1[0, 6] = "Item Name";
                c1FlexGrid1[0, 7] = "JobCardNo";             
                c1FlexGrid1[0, 8] = "Accepted Qty";
                c1FlexGrid1[0, 9] = "Conditional Accept Qty";
                c1FlexGrid1[0, 10] = "Rework Qty";
                c1FlexGrid1[0, 11] = "Rejected Qty";
                c1FlexGrid1[0, 12] = "Remarks";
                
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = BL.StockTransferInspectionSummary(TxtLocationCode.Text, TxtInspectionNo.Text,"", TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess",TxtJobCardNo.Text);

                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i, 1] = dt.Rows[i - 1]["InspNo"].ToString();
                        if (dt.Rows[i - 1]["InspDt"].ToString() != "")
                        {
                            c1FlexGrid1[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["InspDt"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            c1FlexGrid1[i, 2] = "";
                        }
                        c1FlexGrid1[i, 3] = dt.Rows[i - 1]["StockInwardNo"].ToString();
                        if (dt.Rows[i - 1]["StockInwardDate"].ToString() != "")
                        {
                            c1FlexGrid1[i, 4] = Convert.ToDateTime(dt.Rows[i - 1]["StockInwardDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            c1FlexGrid1[i, 4] = "";
                        }
                        
                        c1FlexGrid1[i, 5] = dt.Rows[i - 1]["ProdCode"].ToString();
                        c1FlexGrid1[i, 6] = dt.Rows[i - 1]["ProdName"].ToString();
                        c1FlexGrid1[i, 7] = dt.Rows[i - 1]["JobCardNo"].ToString();
                        c1FlexGrid1[i, 8] = dt.Rows[i - 1]["AccQty"].ToString();
                        c1FlexGrid1[i, 9] = dt.Rows[i - 1]["CondAccQty"];
                        c1FlexGrid1[i, 10] = dt.Rows[i - 1]["ReworkQty"];
                        c1FlexGrid1[i, 11] = dt.Rows[i - 1]["RejQty"].ToString();
                        c1FlexGrid1[i, 12] = dt.Rows[i - 1]["Remarks"].ToString();
                      
                       
                       
                    }

                    c1FlexGrid1.AutoSizeCols();
                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 6, "RejQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 8, "AccQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 9, "CondAccQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 10, "ReworkQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 11, "RejQty");
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

        }
        #endregion


        #region
        public void LoadReportSalesReturnInspection()
        {
            try
            {
                c1FlexGrid1.Cols.Count = 17;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1[0, 0] = "SL No";
                c1FlexGrid1[0, 1] = "Inspection No";
                c1FlexGrid1[0, 2] = "Inspect Date";
                c1FlexGrid1[0, 3] = "Supplier Code";
                c1FlexGrid1[0, 4] = "Item Code";
                c1FlexGrid1[0, 5] = "Inspection Qty";
                c1FlexGrid1[0, 6] = "Reject Qty";
                c1FlexGrid1[0, 7] = "Inspected By";
                c1FlexGrid1[0, 8] = "Approved By";
                c1FlexGrid1[0, 9] = "Accepted Qty";
                c1FlexGrid1[0, 10] = "ConditionAccepted Qty";
                c1FlexGrid1[0, 11] = "Return Party Qty";
                c1FlexGrid1[0, 12] = "Rework Qty";
                c1FlexGrid1[0, 13] = "Grn Pending";
                c1FlexGrid1[0, 14] = "Insp Type";
                c1FlexGrid1[0, 15] = "ChkReturn Grn";
                c1FlexGrid1[0, 16] = "Scrap Qty";

                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = BL.SalesReturnInspectionSummary(TxtLocationCode.Text, TxtInspectionNo.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtMainGroupCode.Text, TxtSubGroupCode.Text, "BtnProcess");

                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i, 1] = dt.Rows[i - 1]["InspNo"].ToString();
                        if (dt.Rows[i - 1]["InspDt"].ToString() != "")
                        {
                            c1FlexGrid1[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["InspDt"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            c1FlexGrid1[i, 2] = "";
                        }
                        c1FlexGrid1[i, 3] = dt.Rows[i - 1]["SuppCode"].ToString();
                        c1FlexGrid1[i, 4] = Convert.ToDateTime(dt.Rows[i - 1]["ItemCode"]).ToString();
                        c1FlexGrid1[i, 5] = dt.Rows[i - 1]["InspQty"].ToString();
                        c1FlexGrid1[i, 6] = dt.Rows[i - 1]["RejQty"].ToString();
                        c1FlexGrid1[i, 7] = dt.Rows[i - 1]["AccQty"].ToString();
                        c1FlexGrid1[i, 8] = dt.Rows[i - 1]["CondiAccQty"];
                        c1FlexGrid1[i, 9] = dt.Rows[i - 1]["ReturnQty"];
                        c1FlexGrid1[i, 10] = dt.Rows[i - 1]["ReworkQty"].ToString();
                        c1FlexGrid1[i, 11] = dt.Rows[i - 1]["GrnPending"].ToString();

                        c1FlexGrid1[i, 12] = dt.Rows[i - 1]["InspBy"].ToString();
                        c1FlexGrid1[i, 13] = dt.Rows[i - 1]["AppBy"].ToString();
                        c1FlexGrid1[i, 14] = dt.Rows[i - 1]["InspType"].ToString();
                        c1FlexGrid1[i, 15] = dt.Rows[i - 1]["chkRetGrn"].ToString();
                        c1FlexGrid1[i, 16] = dt.Rows[i - 1]["ScrapQty"].ToString();
                    }

                    c1FlexGrid1.AutoSizeCols();
                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 6, "RejQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 7, "AccQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 8, "CondAccQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 10, "ReworkQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 16, "ReworkQty");

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

        }
        #endregion

        #region Inprocess Inspection
        public void LoadReportInprocessInspection()
        {
            try
            {
                c1FlexGrid1.Cols.Count = 14;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1[0, 0] = "SL No";
                c1FlexGrid1[0, 1] = "Inspection No";
                c1FlexGrid1[0, 2] = "Inspect Date";
                c1FlexGrid1[0, 3] = "Production No";
                c1FlexGrid1[0, 4] = "Production Date";
                c1FlexGrid1[0, 5] = "Customer PartNo";
                //c1FlexGrid1[0, 6] = "RetItem Name";
                c1FlexGrid1[0, 6] = "Item Code";
                c1FlexGrid1[0, 7] = "Item Name";
                c1FlexGrid1[0, 8] = "JobCard No";
                c1FlexGrid1[0, 9] = "Accepted Qty";
                c1FlexGrid1[0, 10] = "Conditional Accept Qty";
                c1FlexGrid1[0, 11] = "Rework Qty";
                c1FlexGrid1[0, 12] = "Rejected Qty";
                c1FlexGrid1[0, 13] = "Remarks";



                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dt = BL.InprocessInspectionSummary(TxtLocationCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtMainGroupCode.Text, TxtSubGroupCode.Text, "BtnProcess", TxtJobCardNo.Text, TxtRetItemCode.Text);

                if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i, 1] = dt.Rows[i - 1]["InspectionNo"].ToString();
                        if (dt.Rows[i - 1]["InspectDate"].ToString() != "")
                        {
                            c1FlexGrid1[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["InspectDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            c1FlexGrid1[i, 2] = "";
                        }
                        c1FlexGrid1[i, 3] = dt.Rows[i - 1]["ProdNo"].ToString();
                        if (dt.Rows[i - 1]["ProdDate"].ToString() != "" || dt.Rows[i - 1]["ProdDate"].ToString() != null)
                        {
                            c1FlexGrid1[i, 4] = Convert.ToDateTime(dt.Rows[i - 1]["ProdDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            c1FlexGrid1[i, 4] = "";
                        }
                        //c1FlexGrid1[i, 5] = dt.Rows[i - 1]["OperationCode"].ToString();
                        //c1FlexGrid1[i, 6] = dt.Rows[i - 1]["OperationName"].ToString();
                        c1FlexGrid1[i, 5] = dt.Rows[i - 1]["CustomerPartNo"].ToString();
                        c1FlexGrid1[i, 6] = dt.Rows[i - 1]["PartCode"].ToString();
                        c1FlexGrid1[i, 7] = dt.Rows[i - 1]["PartName"];
                        c1FlexGrid1[i, 8] = dt.Rows[i - 1]["JobCardNo"];
                        c1FlexGrid1[i, 9] = dt.Rows[i - 1]["AccQty"].ToString();
                        c1FlexGrid1[i, 10] = dt.Rows[i - 1]["CondAccQty"].ToString();
                        c1FlexGrid1[i, 11] = dt.Rows[i - 1]["ReworkQty"].ToString();
                        c1FlexGrid1[i, 12] = dt.Rows[i - 1]["RejQty"].ToString();
                        c1FlexGrid1[i, 13] = dt.Rows[i - 1]["Remarks"].ToString();
                    }

                    c1FlexGrid1.AutoSizeCols();
                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 9, "AccQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 10, "CondAccQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 11, "ReworkQty");
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 12, "RejQty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion

#region Supplier Inspection

        public void SupLoadReport()
  {


      try
      {
          c1FlexGrid1.Cols.Count = 18;
          c1FlexGrid1.Rows.Count = 1;
          c1FlexGrid1[0, 0] = "Sl.No.";
          c1FlexGrid1[0, 1] = "Inspection No";
          c1FlexGrid1[0, 2] = "Inspection Date";
          c1FlexGrid1[0, 3] = "GRN No";
          c1FlexGrid1[0, 4] = "GRN Date";
          c1FlexGrid1[0, 5] = "Dc No/Dc Date";
          c1FlexGrid1[0, 6] = "Bill No/Bill Date";
          c1FlexGrid1[0, 7] = "Supplier Code";
          c1FlexGrid1[0, 8] = "Supplier Name";
          c1FlexGrid1[0, 9] = "Item Code";
          c1FlexGrid1[0, 10] = "Customer PartNo";
          c1FlexGrid1[0, 11] = "Item Name";
          c1FlexGrid1[0, 12] = "GRN Qty";
          c1FlexGrid1[0, 13] = "Inspection Qty";
          c1FlexGrid1[0, 14] = "Rejected Qty";
          c1FlexGrid1[0, 15] = "Accepted Qty";
          c1FlexGrid1[0, 16] = "Condition AcptQty";
          c1FlexGrid1[0, 17] = "Return Percent";

          c1FlexGrid1.Cols[0].Width = 50;
          c1FlexGrid1.Cols[1].Width = 200;
          c1FlexGrid1.Cols[2].Width = 150;
          c1FlexGrid1.Cols[3].Width = 200;
          c1FlexGrid1.Cols[4].Width = 150;
          c1FlexGrid1.Cols[5].Width = 150;
          c1FlexGrid1.Cols[6].Width = 200;
          c1FlexGrid1.Cols[7].Width = 100;
          c1FlexGrid1.Cols[8].Width = 200;
          c1FlexGrid1.Cols[9].Width = 100;
          c1FlexGrid1.Cols[10].Width = 100;
          c1FlexGrid1.Cols[11].Width = 100;
          c1FlexGrid1.Cols[12].Width = 100;
          c1FlexGrid1.Cols[13].Width = 100;
          c1FlexGrid1.Cols[14].Width = 100;
          c1FlexGrid1.Cols[15].Width = 100;
          c1FlexGrid1.Cols[16].Width = 100;
          c1FlexGrid1.Cols[17].Width = 100;

          DataTable dt = new DataTable();
          DataTable dtL1 = new DataTable();
          DataTable dtL2 = new DataTable();

          dt = BL.SelectInspsumm(TxtLocationCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, TxtItemCode.Text, TxtSupplierCode.Text, TxtFrom.Text, TxtTo.Text,MdlAuto.StrAccYear,TxtMainGroupCode.Text,TxtSubGroupCode.Text); 
            //  BL.SelectSubInsp(TxtLocationCode.Text, TxtInspectionNo.Text, TxtGrnNo.Text, TxtItemCode.Text, TxtSupplierCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtMainGroupCode.Text, TxtSubGroupCode.Text);

          if (dt.Rows.Count > 0)
          {
              for (int i = 1; i <= dt.Rows.Count; i++)
              {
                  c1FlexGrid1.Rows.Add();
                  c1FlexGrid1[i, 1] = dt.Rows[i - 1]["InspNo"].ToString();
                  c1FlexGrid1[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["InspDt"]).ToString("dd/MM/yyyy");
                  c1FlexGrid1[i, 3] = dt.Rows[i - 1]["GRNNo"].ToString();
                  c1FlexGrid1[i, 4] = Convert.ToDateTime(dt.Rows[i - 1]["GRNDt"]).ToString("dd/MM/yyyy");

                  String DcDate;
                  DcDate = Convert.ToString(dt.Rows[i - 1]["DCDate"]);
                  if (DcDate.ToString() == "")
                  {
                      c1FlexGrid1[i, 5] = dt.Rows[i - 1]["DcNo"].ToString();
                  }
                  else
                  {

                      c1FlexGrid1[i, 5] = dt.Rows[i - 1]["DcNo"].ToString() + "-" + Convert.ToDateTime(DcDate).ToString("dd/MM/yyyy");
                  }
                  String BillDate;
                  BillDate = Convert.ToString(dt.Rows[i - 1]["BillDate"]);
                  if (BillDate.ToString() == "")
                  {
                      c1FlexGrid1[i, 6] = dt.Rows[i - 1]["BillNo"].ToString();
                  }
                  else
                  {
                      c1FlexGrid1[i, 6] = dt.Rows[i - 1]["BillNo"].ToString() + "-" + Convert.ToDateTime(BillDate).ToString("dd/MM/yyyy"); 
                  }

                  c1FlexGrid1[i, 7] = dt.Rows[i - 1]["SuppCode"].ToString();
                  c1FlexGrid1[i, 8] = dt.Rows[i - 1]["PartyName"].ToString();
                  c1FlexGrid1[i, 9] = dt.Rows[i - 1]["ItemCode"].ToString();
                  c1FlexGrid1[i, 10] = dt.Rows[i - 1]["CustomerPartNo"].ToString();
                  c1FlexGrid1[i, 11] = dt.Rows[i - 1]["ItemName"].ToString();
                  c1FlexGrid1[i, 12] = dt.Rows[i - 1]["GRNQty"].ToString();
                  c1FlexGrid1[i, 13] = dt.Rows[i - 1]["InspectionQty"].ToString();
                  c1FlexGrid1[i, 14] = dt.Rows[i - 1]["RejQty"].ToString();
                  c1FlexGrid1[i, 15] = dt.Rows[i - 1]["AcceptedQty"].ToString();
                  c1FlexGrid1[i, 16] = dt.Rows[i - 1]["ConditionAcptQty"].ToString();


                  if (Convert.ToDouble(dt.Rows[i - 1]["InspectionQty"]) > 0)
                  {
                      if (Convert.ToDouble(dt.Rows[i - 1]["RejQty"]) > 0)
                      {
                          c1FlexGrid1[i, 17] = ((Convert.ToDouble(dt.Rows[i - 1]["RejQty"])) / (Convert.ToDouble(dt.Rows[i - 1]["InspectionQty"])) * 100).ToString("F2");
                      }
                      else
                      {
                          c1FlexGrid1[i, 17] = 0;
                      }
                  }
                  else
                  {
                      c1FlexGrid1[i, 1176] = 0;
                  }

              }


              SW.SWRowHeaderNocomp(c1FlexGrid1);
              for (int c = 12; c < c1FlexGrid1.Cols.Count - 1; c++)
              {
                  c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                  c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
              }
          }
      }
      catch (Exception ex)
      {
          MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
      }
  }
#endregion 


        private void btnRefresh_Click(object sender, EventArgs e)
        {
            dt.Rows.Clear();
            SW.SWCntrlsClear(this);
            CmbPrint.SelectedIndex = 1;
            DtMrSumm.Rows.Clear();
            DtScinsp.Rows.Clear();
            dtL2.Rows.Clear();
            DtSuppInsp.Rows.Clear();
            c1FlexGrid1.Rows.Count = 0;
            c1FlexGrid1.Rows.Count = 1;
            EnterLeave();
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            //if (CmbPrint.Text == "Export To Excel")
            //{
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            //}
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
         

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

        private void TxtSupplierName_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Supplier Inspection")
            {
                SW.SWCntrlsClear(this);
                DtMrSumm.Rows.Clear();
                DtScinsp.Rows.Clear();
                dtL2.Rows.Clear();
                DtSuppInsp.Rows.Clear();
                // c1FlexGrid1.Rows.Count = 0;

                LblGrnNo.Visible = true;
                TxtGrnNo.Visible = true;
                TxtSupplierName.Visible = true;
                LblScCode.Visible = true;
                LblScCode.Text = "Supplier :";
                LblGrnNo.Text = " Grn No :";
                LblIInspNo.Text = "Inspection No :";
                TxtJobCardNo.Visible = false;
                label5.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label7.Visible = false;
                EnterLeave();
            }
            else if (CmbType.Text == "SubContractor Inspection")
            {
                DtMrSumm.Rows.Clear();
                DtScinsp.Rows.Clear();
                dtL2.Rows.Clear();
                DtSuppInsp.Rows.Clear();
                // c1FlexGrid1.Rows.Count = 0;

                SW.SWCntrlsClear(this);

                LblGrnNo.Visible = true;
                TxtGrnNo.Visible = true;
                TxtSupplierCode.Visible = true;
                TxtSupplierName.Visible = true;
                LblScCode.Visible = true;
                LblScCode.Text = "SubContractor :";
                LblGrnNo.Text = " Grn No :";
                LblIInspNo.Text = "Inspection No :";
                TxtJobCardNo.Visible = false;
                label5.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label7.Visible = false;
                EnterLeave();
            }
            else if (CmbType.Text == "Material Return")
            {
                DtMrSumm.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtMrSumm.Rows.Clear();
                DtScinsp.Rows.Clear();
                dtL2.Rows.Clear();
                DtSuppInsp.Rows.Clear();
                //  c1FlexGrid1.Rows.Count = 0;
                LblGrnNo.Visible = true;
                TxtGrnNo.Visible = true;
                TxtSupplierName.Visible = true;
                //TxtSupplierName.Visible = false;
                TxtSupplierCode.Size = new Size(222, 21);
                LblScCode.Visible = true;
                LblScCode.Text = "JobCard No :";
                LblIInspNo.Text = "Issue No :";
                LblGrnNo.Text = "Mrn No :";
                TxtJobCardNo.Visible = false;
                label5.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label7.Visible = false;
                EnterLeave();
           
            }
            else if (CmbType.Text == "Final Inspection")
            {
                dtL2.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtMrSumm.Rows.Clear();
                DtScinsp.Rows.Clear();
                dtL2.Rows.Clear();
                DtSuppInsp.Rows.Clear();
                //  c1FlexGrid1.Rows.Count = 0;

                TxtSupplierCode.Visible = false;
                LblGrnNo.Visible = false;
                TxtGrnNo.Visible = false;
                TxtSupplierName.Visible = false;
                TxtSupplierCode.Size = new Size(222, 21);
                LblScCode.Visible = false;
                LblScCode.Text = "JobCard No :";
                LblIInspNo.Text = "Inspection No :";
                TxtJobCardNo.Visible = false;
                label5.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label7.Visible = false;
                EnterLeave();
            }
            if (CmbType.Text == "Inprocess Inspection")
            {
                dtL2.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtMrSumm.Rows.Clear();
                DtScinsp.Rows.Clear();
                dtL2.Rows.Clear();
                DtSuppInsp.Rows.Clear();
                //  c1FlexGrid1.Rows.Count = 0;

                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                LblScCode.Visible = false;
                //LblScCode.Text = "JobCard No :";
                LblIInspNo.Text = "Inspection No :";
                LblGrnNo.Text = "Prod No :";
                LblGrnNo.Visible = false;
                TxtGrnNo.Visible = false;
                TxtJc.Visible = false;
                label4.Visible = false;
                LblF1Help.Visible = false;
                TxtJobCardNo.Visible = true;
                label5.Visible = true;
                TxtRetItemCode.Visible = true;
                TxtRetItemName.Visible = true;
                label7.Visible = true;
                EnterLeave();

            }
            else if (CmbType.Text == "SalesReturnInspection")
            {
                dtL2.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtMrSumm.Rows.Clear();
                DtScinsp.Rows.Clear();
                dtL2.Rows.Clear();
                DtSuppInsp.Rows.Clear();
                //  c1FlexGrid1.Rows.Count = 0;

                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                LblScCode.Visible = false;
                //LblScCode.Text = "JobCard No :";
                LblIInspNo.Text = "Inspection No :";
                LblGrnNo.Text = "Prod No :";
                LblGrnNo.Visible = false;
                TxtGrnNo.Visible = false;
                TxtJc.Visible = false;
                label4.Visible = false;
                LblF1Help.Visible = false;
                TxtJobCardNo.Visible = true;
                label5.Visible = true;
                TxtRetItemCode.Visible = false ;
                TxtRetItemName.Visible = false;
                TxtJobCardNo.Visible = false;
                label7.Visible = false;
                label5.Visible = false;
                EnterLeave();

            }
            else if (CmbType.Text == "StockTransferInspection")
            {
                dtL2.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtMrSumm.Rows.Clear();
                DtScinsp.Rows.Clear();
                dtL2.Rows.Clear();
                DtSuppInsp.Rows.Clear();
                //  c1FlexGrid1.Rows.Count = 0;

                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                LblScCode.Visible = false;
                //LblScCode.Text = "JobCard No :";
                //LblIInspNo.Text = "Inspection No :";
                //LblGrnNo.Text = "Prod No :";
                //LblGrnNo.Visible = false;
                LblGrnNo.Visible = false;
                TxtGrnNo.Visible = false;
                TxtJc.Visible = false;
                label4.Visible = false;
                LblF1Help.Visible = false;
                TxtJobCardNo.Visible = true;
                label5.Visible = true;
                TxtMainGroupCode.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                TxtJobCardNo.Visible = true;
                label7.Visible = true;
                label5.Visible = false;
                label2.Visible = false;

                TxtMainGroupName.Visible = false;
                label3.Visible = false;
                TxtSubGroupName.Visible = false;
                EnterLeave();

            }
        }

        private void TxtLocationCode_Enter_1(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text == "Press F1 For Choose")
            {
                TxtLocationCode.Text = "";
                TxtLocationCode.ForeColor = Color.Black;
            }
          
        }

        private void TxtLocationCode_Leave_1(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text.Length == 0)
            {
                TxtLocationCode.Text = "Press F1 For Choose";
                TxtLocationCode.ForeColor = Color.LightGray;
            }
           
        }

        private void TxtGrnNo_Leave(object sender, EventArgs e)
        {
            if (TxtGrnNo.Text.Length == 0)
            {
                TxtGrnNo.Text = "Press F1 For Choose";
                TxtGrnNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtGrnNo_Enter(object sender, EventArgs e)
        {
            if (TxtGrnNo.Text == "Press F1 For Choose")
            {
                TxtGrnNo.Text = "";
                TxtGrnNo.ForeColor = Color.Black;
            }
        }

        private void TxtInspectionNo_Enter(object sender, EventArgs e)
        {
            if (TxtInspectionNo.Text == "Press F1 For Choose")
            {
                TxtInspectionNo.Text = "";
                TxtInspectionNo.ForeColor = Color.Black;
            }
           
        }

        private void TxtInspectionNo_Leave(object sender, EventArgs e)
        {
            if (TxtInspectionNo.Text.Length == 0)
            {
                TxtInspectionNo.Text = "Press F1 For Choose";
                TxtInspectionNo.ForeColor = Color.LightGray;
            }
           
        }

        private void TxtSupplierCode_Enter(object sender, EventArgs e)
        {
            if (TxtSupplierCode.Text == "Press F1 For Choose")
            {
                TxtSupplierCode.Text = "";
                TxtSupplierCode.ForeColor = Color.Black;
            }
            
        }

        private void TxtSupplierCode_Leave(object sender, EventArgs e)
        {
            if (TxtSupplierCode.Text.Length == 0)
            {
                TxtSupplierCode.Text = "Press F1 For Choose";
                TxtSupplierCode.ForeColor = Color.LightGray;
            }
          
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            if (TxtItemCode.Text == "Press F1 For Choose")
            {
                TxtItemCode.Text = "";
                TxtItemCode.ForeColor = Color.Black;
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            if (TxtItemCode.Text.Length == 0)
            {
                TxtItemCode.Text = "Press F1 For Choose";
                TxtItemCode.ForeColor = Color.LightGray;
            }
        }

        private void FrmSummaryRpts_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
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

        private void TxtJc_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("JC");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Location Code", SW.strCompanyName);
                TxtLocationCode.Focus();
            }
        }

        private void TxtJc_KeyDown(object sender, KeyEventArgs e)
        {
             int keyCode = (int)Keys.F1;
             if ((int)e.KeyCode == keyCode)
             {
                 if (TxtLocationCode.Text != "")
                 {
                     Callsearch("JC");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                     FrmV.Show(this);
                 }
                 else
                 {

                     MessageBox.Show("Select Location Code", SW.strCompanyName);
                     TxtLocationCode.Focus();
                 }
             }
             else
             {
                 e.SuppressKeyPress = false;
             }

        }

        private void TxtJc_KeyPress(object sender, KeyPressEventArgs e)
        {
             if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }

                }
             else
             {
                 e.Handled = true;
                 MessageBox.Show("Select Location Code", SW.strCompanyName);
                 TxtLocationCode.Focus();
             }
        }

        private void TxtJc_Enter(object sender, EventArgs e)
        {

        }

        private void TxtJc_Leave(object sender, EventArgs e)
        {

        }

        private void TxtMainGroupName_DoubleClick(object sender, EventArgs e)
        {

            if (TxtLocationCode.Text != "")
            {
                if (CmbType.Text == "SubContractor Inspection")
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Production Inspection")
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Supplier Inspection")
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Material Return")
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Final Inspection")
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Inprocess Inspection")
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "SalesReturnInspection")
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }

            }
            else
            {
                MessageBox.Show("Select Location Code", SW.strCompanyName);
                TxtLocationCode.Focus();
            }
        }

        private void TxtMainGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
          
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGroupName_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("Main");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                    
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
                        TxtLocationCode.Focus();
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

        private void TxtMainGroupName_Enter(object sender, EventArgs e)
        {
            if (TxtMainGroupName.Text == "Press F1 For Choose")
            {
                TxtMainGroupName.Text = "";
                TxtMainGroupName.ForeColor = Color.Black;
            }

        }

        private void TxtMainGroupName_Leave(object sender, EventArgs e)
        {
            if (TxtMainGroupName.Text.Length == 0)
            {
                TxtMainGroupName.Text = "Press F1 For Choose";
                TxtMainGroupName.ForeColor = Color.LightGray;
            }
        }

        private void TxtSubGroupName_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (CmbType.Text == "SubContractor Inspection")
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Production Inspection")
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Supplier Inspection")
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Material Return")
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Final Inspection")
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "Inprocess Inspection")
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }
                else if (CmbType.Text == "SalesReturnInspection")
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                    FrmV.Show(this);
                }

            }
            else
            {
                MessageBox.Show("Select Location Code", SW.strCompanyName);
                TxtLocationCode.Focus();
            }
        }

        private void TxtSubGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }

                    }
                    TxtInspectionNo.Clear();
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (CmbType.Text == "SubContractor Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Production Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }

                        else if (CmbType.Text == "Supplier Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Material Return")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Final Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "SalesReturnInspection")
                        {
                            Callsearch("Sub");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }

                    }
                    else
                    {
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
                        TxtLocationCode.Focus();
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

        private void TxtSubGroupName_Enter(object sender, EventArgs e)
        {
            if (TxtSubGroupName.Text == "Press F1 For Choose")
            {
                TxtSubGroupName.Text = "";
                TxtSubGroupName.ForeColor = Color.Black;
            }
        }

        private void TxtSubGroupName_Leave(object sender, EventArgs e)
        {
            if (TxtSubGroupName.Text.Length == 0)
            {
                TxtSubGroupName.Text = "Press F1 For Choose";
                TxtSubGroupName.ForeColor = Color.LightGray;
            }
        }
        private void EnterLeave()
        {
            TxtLocationCode.ForeColor = Color.Gray;
            TxtLocationCode.Text = "Press F1 For Choose";
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave_1);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter_1);

            TxtGrnNo.ForeColor = Color.Gray;
            TxtGrnNo.Text = "Press F1 For Choose";
            this.TxtGrnNo.Leave += new System.EventHandler(this.TxtGrnNo_Leave);
            this.TxtGrnNo.Enter += new System.EventHandler(this.TxtGrnNo_Enter);

            TxtMainGroupName.ForeColor = Color.Gray;
            TxtMainGroupName.Text = "Press F1 For Choose";
            this.TxtMainGroupName.Leave += new System.EventHandler(this.TxtMainGroupName_Leave);
            this.TxtMainGroupName.Enter += new System.EventHandler(this.TxtMainGroupName_Enter);

            TxtSubGroupName.ForeColor = Color.Gray;
            TxtSubGroupName.Text = "Press F1 For Choose";
            this.TxtSubGroupName.Leave += new System.EventHandler(this.TxtSubGroupName_Leave);
            this.TxtSubGroupName.Enter += new System.EventHandler(this.TxtSubGroupName_Enter);

            TxtInspectionNo.ForeColor = Color.Gray;
            TxtInspectionNo.Text = "Press F1 For Choose";
            this.TxtInspectionNo.Leave += new System.EventHandler(this.TxtInspectionNo_Leave);
            this.TxtInspectionNo.Enter += new System.EventHandler(this.TxtInspectionNo_Enter);

            TxtSupplierCode.ForeColor = Color.Gray;
            TxtSupplierCode.Text = "Press F1 For Choose";
            this.TxtSupplierCode.Leave += new System.EventHandler(this.TxtSupplierCode_Leave);
            this.TxtSupplierCode.Enter += new System.EventHandler(this.TxtSupplierCode_Enter);

            TxtItemCode.ForeColor = Color.Gray;
            TxtItemCode.Text = "Press F1 For Choose";
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);

        }

        private void Emp()
        {
            if (TxtLocationCode.Text == "Press F1 For Choose")
            {
                TxtLocationCode.Text = "";
            }
            if (TxtGrnNo.Text == "Press F1 For Choose")
            {
                TxtGrnNo.Text = "";
            }
            if (TxtMainGroupName.Text == "Press F1 For Choose")
            {
                TxtMainGroupName.Text = "";
            }

            if (TxtSubGroupName.Text == "Press F1 For Choose")
            {
                TxtSubGroupName.Text = "";
            }
            if (TxtInspectionNo.Text == "Press F1 For Choose")
            {
                TxtInspectionNo.Text = "";
            }
            if (TxtSupplierCode.Text == "Press F1 For Choose")
            {
                TxtSupplierCode.Text = "";
            }
            if (TxtItemCode.Text == "Press F1 For Choose")
            {
                TxtItemCode.Text = "";
            }
        }

        private void Emp1()
        {
            if (TxtLocationCode.Text == "")
            {
                TxtLocationCode.ForeColor = Color.Gray;
                TxtLocationCode.Text = "Press F1 For Choose";
                this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave_1);
                this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter_1);

            }
            if (TxtGrnNo.Text == "")
            {
                TxtGrnNo.ForeColor = Color.Gray;
                TxtGrnNo.Text = "Press F1 For Choose";
                this.TxtGrnNo.Leave += new System.EventHandler(this.TxtGrnNo_Leave);
                this.TxtGrnNo.Enter += new System.EventHandler(this.TxtGrnNo_Enter);

            }
            if (TxtMainGroupName.Text == "")
            {
                TxtMainGroupName.ForeColor = Color.Gray;
                TxtMainGroupName.Text = "Press F1 For Choose";
                this.TxtMainGroupName.Leave += new System.EventHandler(this.TxtMainGroupName_Leave);
                this.TxtMainGroupName.Enter += new System.EventHandler(this.TxtMainGroupName_Enter);
            }
            if (TxtSubGroupName.Text == "")
            {
                TxtSubGroupName.ForeColor = Color.Gray;
                TxtSubGroupName.Text = "Press F1 For Choose";
                this.TxtSubGroupName.Leave += new System.EventHandler(this.TxtSubGroupName_Leave);
                this.TxtSubGroupName.Enter += new System.EventHandler(this.TxtSubGroupName_Enter);
            }
            if (TxtInspectionNo.Text == "")
            {
                TxtInspectionNo.ForeColor = Color.Gray;
                TxtInspectionNo.Text = "Press F1 For Choose";
                this.TxtInspectionNo.Leave += new System.EventHandler(this.TxtInspectionNo_Leave);
                this.TxtInspectionNo.Enter += new System.EventHandler(this.TxtInspectionNo_Enter);
            }
            if (TxtSupplierCode.Text == "")
            {
                TxtSupplierCode.ForeColor = Color.Gray;
                TxtSupplierCode.Text = "Press F1 For Choose";
                this.TxtSupplierCode.Leave += new System.EventHandler(this.TxtSupplierCode_Leave);
                this.TxtSupplierCode.Enter += new System.EventHandler(this.TxtSupplierCode_Enter);
            }
            if (TxtItemCode.Text == "")
            {
                TxtItemCode.ForeColor = Color.Gray;
                TxtItemCode.Text = "Press F1 For Choose";
                this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
                this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            }        

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (CmbType.Text == "Inprocess Inspection")
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }
                    else if (CmbType.Text == "StockTransferInspection")
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }

                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "Press F1 For Choose")
                    {
                        if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                        else if (CmbType.Text == "StockTransferInspection")
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.Handled = true;
                        TxtJobCardNo.Clear();
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
                        TxtLocationCode.Focus();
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

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else if (CmbType.Text == "StockTransferInspection")
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    TxtJobCardNo.Clear();
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetItemCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (CmbType.Text == "Inprocess Inspection")
                    {
                        Callsearch("RetItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                        FrmV.Show(this);
                    }

                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "Press F1 For Choose")
                    {
                        if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("RetItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.Handled = true;
                        TxtJobCardNo.Clear();
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
                        TxtLocationCode.Focus();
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

        private void TxtRetItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "Press F1 For Choose")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbType.Text == "Inprocess Inspection")
                        {
                            Callsearch("RetItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    TxtJobCardNo.Clear();
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void c1FlexGrid1_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNoComp(c1FlexGrid1);
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtFrom.Text != "")
                //{
                //    if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                //    {
                //        String year = SW.AccountYear().Substring(5, 4);
                //        TxtFrom.Text = "01/03/" + (Convert.ToDouble(year) - 1).ToString();
                //        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //    }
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {

        }




    }
}
