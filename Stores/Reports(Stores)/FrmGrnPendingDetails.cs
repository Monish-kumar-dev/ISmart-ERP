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
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmGrnPendingDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();
       
        //private C1.Pdf.C1PdfDocument _c1pdf;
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

        public FrmGrnPendingDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWFormColor(this);
                //SW.SWLabelColor(this);
                SW.SWGridColor(GrdRejStock);
                SW.SWRowHeaderNocomp(flxGrdRej);
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                flxGrdRej.Rows.Count = 1;
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                if (ChkSchedule.Checked == false)
                {
                    switch (_strOpt)
                    {

                        case "PONo":
                            if (CmbReportType.Text == "Supplier")
                            {
                                if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,ItemCode,ItemName from ViwSupGrnPendRpt Where LocationCode='" + TxtLocCode.Text + "' and Accyear='" + MdlAuto.StrAccYear + "'", "PONo", "PoNo", "ItemCode", this, "Where", "Po No", "Item Code", "Desc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,ItemCode,ItemName from ViwSupGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and Accyear='" + MdlAuto.StrAccYear + "' and ItemCode='" + TxtItemCode.Text + "'", "PONo", "PoNo", "ItemCode", this, "Where", "Po No", "Item Code", "Desc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,ItemCode,ItemName from ViwSupGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and Accyear='" + MdlAuto.StrAccYear + "' and SuppCode='" + TxtSuppCode.Text + "'", "PONo", "PoNo", "ItemCode", this, "Where", "Po No", "Item Code", "Desc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,ItemCode,ItemName from ViwSupGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and Accyear='" + MdlAuto.StrAccYear + "'and ItemCode='" + TxtItemCode.Text + "' and SuppCode='" + TxtSuppCode.Text + "'", "PONo", "PoNo", "ItemCode", this, "Where", "Po No", "Item Code", "Desc", "ItemName", "ItemName", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                            else
                            {
                                if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,SCGrnNo from ViwSCGrnPendRpt Where LocationCode='" + TxtLocCode.Text + "' and Accyr='" + MdlAuto.StrAccYear+"'", "PONo", "PoNo", "SCGrnNo", this, "Where", "Po No", "SCGrn No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,SCGrnNo from ViwSCGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and ProdCode='" + TxtItemCode.Text + "' and Accyr='" + MdlAuto.StrAccYear + "'", "PONo", "PoNo", "SCGrnNo", this, "Where", "Po No", "SCGrn No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,SCGrnNo from ViwSCGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and SCCode='" + TxtSuppCode.Text + "' and Accyr='" + MdlAuto.StrAccYear + "'", "PONo", "PoNo", "SCGrnNo", this, "Where", "Po No", "SCGrn No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT PoNo,SCGrnNo from ViwSCGrnPendRpt where LocationCode='" + TxtLocCode.Text + "'and ProdCode='" + TxtItemCode.Text + "' and SCCode='" + TxtSuppCode.Text + "' and Accyr='" + MdlAuto.StrAccYear + "'", "PONo", "PoNo", "SCGrnNo", this, "Where", "Po No", "SCGrn No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                            break;

                        case "ItemCode":
                            if (CmbReportType.Text == "Supplier")
                            {
                                if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch(" Select DISTINCT ItemCode,ItemName from ViwSupGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and Accyear='" + MdlAuto.StrAccYear + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch(" Select DISTINCT ItemCode,ItemName from ViwSupGrnPendRpt where LocationCode='" + TxtLocCode.Text + "'and PoNo='" + TxtPONo.Text + "' and Accyear='" + MdlAuto.StrAccYear + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch(" Select DISTINCT ItemCode,ItemName from ViwSupGrnPendRpt where LocationCode='" + TxtLocCode.Text + "'and SuppCode='" + TxtSuppCode.Text + "' and Accyear='" + MdlAuto.StrAccYear + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch(" Select DISTINCT ItemCode,ItemName from ViwSupGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and PoNo='" + TxtPONo.Text + "' and SuppCode='" + TxtSuppCode.Text + "' and Accyear='" + MdlAuto.StrAccYear + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                            else
                            {

                                if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT ProdCode,ProdName from ViwSCGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and Accyr='" + MdlAuto.StrAccYear + "'", "ItemCode", "ProdCode", "ProdName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT ProdCode,ProdName from ViwSCGrnPendRpt where LocationCode='" + TxtLocCode.Text + "'and PoNo='" + TxtPONo.Text + "' and Accyr='" + MdlAuto.StrAccYear + "'", "ItemCode", "ProdCode", "ProdName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT ProdCode,ProdName from ViwSCGrnPendRpt where LocationCode='" + TxtLocCode.Text + "'and SCCode='" + TxtSuppCode.Text + "' and Accyr='" + MdlAuto.StrAccYear + "'", "ItemCode", "ProdCode", "ProdName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT ProdCode,ProdName from ViwSCGrnPendRpt where LocationCode='" + TxtLocCode.Text + "' and PoNo='" + TxtPONo.Text + "' and SCCode='" + TxtSuppCode.Text + "' and Accyr='" + MdlAuto.StrAccYear + "'", "ItemCode", "ProdCode", "ProdName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }

                            break;

                        case "SupplierCode":
                            if (CmbReportType.Text == "Supplier")
                            {
                                if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtItemCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SuppCode,b.PartyName from ViwSupGrnPendRpt a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType='Supplier' and LocationCode='" + TxtLocCode.Text + "' and a.Accyear='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtItemCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SuppCode,b.PartyName from ViwSupGrnPendRpt a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType='Supplier' and LocationCode='" + TxtLocCode.Text + "' and PoNo='" + TxtPONo.Text + "' and a.Accyear='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtItemCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SuppCode,b.PartyName from ViwSupGrnPendRpt a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType='Supplier' and LocationCode='" + TxtLocCode.Text + "'and ItemCode='" + TxtItemCode.Text + "' and a.Accyear='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtItemCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SuppCode,b.PartyName from ViwSupGrnPendRpt a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and b.PartyType='Supplier' and LocationCode='" + TxtLocCode.Text + "'and PoNo='" + TxtPONo.Text + "' and ItemCode='" + TxtItemCode.Text + "' and a.Accyear='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                            else
                            {
                                if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtItemCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SCCode,b.PartyName from ViwSCGrnPendRpt a,Tbl_VendorHd b where a.SCCode=b.PartyCode and b.PartyType='SubContractor' and LocationCode='" + TxtLocCode.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtItemCode.Text == "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SCCode,b.PartyName from ViwSCGrnPendRpt a,Tbl_VendorHd b where a.SCCode=b.PartyCode and b.PartyType='SubContractor' and LocationCode='" + TxtLocCode.Text + "' and PoNo='" + TxtPONo.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SCCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtItemCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SCCode,b.PartyName from ViwSCGrnPendRpt a,Tbl_VendorHd b where a.SCCode=b.PartyCode and b.PartyType='SubContractor' and LocationCode='" + TxtLocCode.Text + "'and ItemCode='" + TxtItemCode.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SCCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtItemCode.Text != "")
                                {
                                    SW.SWComSearch("Select DISTINCT a.SCCode,b.PartyName from ViwSCGrnPendRpt a,Tbl_VendorHd b where a.SCCode=b.PartyCode and b.PartyType='SubContractor' and LocationCode='" + TxtLocCode.Text + "'and PoNo='" + TxtPONo.Text + "' and ItemCode='" + TxtItemCode.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "'", "SupplierCode", "a.SCCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }

                            break;

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                    }
                }
                else
                {
                    switch (_strOpt)
                    {

                        case "PONo":
                            if (CmbReportType.Text == "Supplier")
                            {
                                 string str = "Select DISTINCT PoNo,ItemCode,ItemName from ViwSupGrnSchedulePendRpt where 1=1";

                                if (TxtLocCode.Text != "")
                                {
                                    str = str + "and" + " " + "LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + "and" + " " + "ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSuppCode.Text != "")
                                {
                                    str = str + "and" + " " + "SuppCode=" + "'" + TxtSuppCode.Text + "'";
                                }
                                if (TxtSchedule.Text != "")
                                {
                                    str = str + "and" + " " + "SchlNo=" + "'" + TxtSchedule.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str = str + "and" + " " + "ScheduleMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str, "PONo", "PoNo", "ItemCode", this, "where", "Po No", "Item Code", "Desc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else
                            {

                                string str1 = "Select DISTINCT PoNo,SCGrnNo from ViwSCGrnSchedulePendRpt where 1=1";

                                if (TxtLocCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSuppCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "SuppCode=" + "'" + TxtSuppCode.Text + "'";
                                }
                                if (TxtSchedule.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "ScheduleNo=" + "'" + TxtSchedule.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "SchMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str1, "PONo", "PoNo", "SCGrnNo", this, "where", "Po No", "SC Grn No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                              
                            }
                            break;

                        case "ItemCode":
                            if (CmbReportType.Text == "Supplier")
                            {


                                string str = "Select DISTINCT a.ItemCode,a.ItemName,b.CustomerPartNo from ViwSupGrnSchedulePendRpt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode";
                                
                                if (TxtLocCode.Text != "")
                                {
                                    str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtPONo.Text != "")
                                {
                                    str = str + "and" + " " + "a.PoNo=" + "'" + TxtPONo.Text + "'";
                                }
                                if (TxtSuppCode.Text != "")
                                {
                                    str = str + "and" + " " + "a.SuppCode=" + "'" + TxtSuppCode.Text + "'";
                                }
                                if (TxtSchedule.Text != "")
                                {
                                    str = str + "and" + " " + "a.SchlNo=" + "'" + TxtSchedule.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str = str + "and" + " " + "a.ScheduleMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str, "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "ItemCode", "ItemName ","Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else
                            {


                                string str1 = "Select DISTINCT ProdCode,ProdName,CustomerPartNo from ViwSCGrnSchedulePendRpt a,Tbl_itemhd b where a.ProdCode=b.ItemCode";

                                if (TxtLocCode.Text != "")
                                {
                                    str1 = str1 + " and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtPONo.Text != "")
                                {
                                    str1 = str1 + " and" + " " + "a.PoNo=" + "'" + TxtPONo.Text + "'";
                                }
                                if (TxtSuppCode.Text != "")
                                {
                                    str1 = str1 + " and" + " " + "a.SCCode=" + "'" + TxtSuppCode.Text + "'";
                                }
                                if (TxtSchedule.Text != "")
                                {
                                    str1 = str1 + " and" + " " + "a.ScheduleNo=" + "'" + TxtSchedule.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str1 = str1 + " and" + " " + "a.SchMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str1, "ItemCode", "ProdCode", "ProdName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                               
                            }

                            break;

                        case "SupplierCode":
                            if (CmbReportType.Text == "Supplier")
                            {

                                string str = "Select DISTINCT a.SuppCode,b.PartyName from ViwSupGrnSchedulePendRpt a,Tbl_VendorHd b where  a.SuppCode=b.PartyCode and b.PartyType='Supplier'";

                                if (TxtLocCode.Text != "")
                                {
                                    str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtPONo.Text != "")
                                {
                                    str = str + "and" + " " + "a.PoNo=" + "'" + TxtPONo.Text + "'";
                                }
                                if (TxtSchedule.Text != "")
                                {
                                    str = str + "and" + " " + "a.SchlNo=" + "'" + TxtSchedule.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str = str + "and" + " " + "a.ScheduleMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str, "SupplierCode", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               
                            }
                            else
                            {

                                string str1 = "Select DISTINCT a.SCCode,b.PartyName from ViwSCGrnSchedulePendRpt a,Tbl_VendorHd b where a.SCCode=b.PartyCode and b.PartyType='SubContractor'";

                                if (TxtLocCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtPONo.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "a.PoNo=" + "'" + TxtPONo.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "a.ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSchedule.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "a.ScheduleNo=" + "'" + TxtSchedule.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "a.SchMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str1, "SupplierCode", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                               

                             
                            }

                            break;
                        case "ScheduleNo":
                            if (CmbReportType.Text == "Supplier")
                            {

                                string str = "Select DISTINCT SchlNo from ViwSupGrnSchedulePendRpt where 1=1";

                                if (TxtLocCode.Text != "")
                                {
                                    str = str + "and" + " " + "LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + "and" + " " + "ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSuppCode.Text != "")
                                {
                                    str = str + "and" + " " + "SCCode=" + "'" + TxtSuppCode.Text + "'";
                                }
                                if (TxtPONo.Text != "")
                                {
                                    str = str + "and" + " " + "PoNo=" + "'" + TxtPONo.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str = str + "and" + " " + "ScheduleMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str, "ScheduleNo", "SchlNo", "", this, "where", "Schedule No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               
                            }
                            else
                            {

                                string str1 = "Select DISTINCT ScheduleNo from ViwSCGrnSchedulePendRpt where 1=1";

                                if (TxtLocCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtPONo.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "PoNo=" + "'" + TxtPONo.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "ProdCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSuppCode.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "SCCode=" + "'" + TxtSuppCode.Text + "'";
                                }
                                if (Cmbmonth.Text != "")
                                {
                                    str1 = str1 + "and" + " " + "SchMonth=" + "'" + Cmbmonth.Text + "'";
                                }
                                SW.SWComSearch(str1, "ScheduleNo", "ScheduleNo", "", this, "where", "Schedule No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               
                            }

                            break;
                            
                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "PONo":
                        TxtPONo.Text = FrmView.listvar;
                        break;

                    case "ItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "SupplierCode":
                        TxtSuppName.Text = FrmView.ListSubVar;
                        TxtSuppCode.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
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


        private void FrmJobInitiationNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroupcode_KeyDown(object sender, KeyEventArgs e)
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

        private void GrdSubAssemply_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRejStock);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubAssemply_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdRejStock, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                e.SuppressKeyPress = false;
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdRejStock);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdRejStock.Rows.Insert(GrdRejStock.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdRejStock);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (ChkSchedule.Checked == false)
            {
                if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                if (CmbReportType.Text == "Supplier")
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
                    {
                        int j = 0;
                        dt = BL.SelectSupPendingStock("", "", "", TxtLocCode.Text, "SupPendingAll");

                        //lirow = 9;
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["GrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AcceptedQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejQty"].ToString();
                                flxGrdRej[i, 12] = (Convert.ToDouble(dt.Rows[j]["OrdQty"]) - Convert.ToDouble(dt.Rows[j]["GRNQty"])).ToString();
                                j++;

                            }

                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }

                }
                else
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
                    {
                        int j = 0;
                        dt = BL.SelectSupPendingStock("", "", "", TxtLocCode.Text, "SCPendingAll");

                        //lirow = 9;
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["SCGrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AccptQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejctQty"].ToString();
                                flxGrdRej[i, 12] = dt.Rows[j]["ReworkQty"].ToString();
                                j++;

                            }

                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }

                if (CmbReportType.Text == "Supplier")
                {

                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
                    {
                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, "", "", TxtLocCode.Text, "PoNo");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["GrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AcceptedQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejQty"].ToString();
                                flxGrdRej[i, 12] = (Convert.ToDouble(dt.Rows[j]["OrdQty"]) - Convert.ToDouble(dt.Rows[j]["GRNQty"])).ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }
                else
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
                    {
                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, "", "", TxtLocCode.Text, "SCPoNo");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["SCGrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AccptQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejctQty"].ToString();
                                flxGrdRej[i, 12] = dt.Rows[j]["ReworkQty"].ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }

                if (CmbReportType.Text == "Supplier")
                {

                    if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock("", "", TxtSuppCode.Text, TxtLocCode.Text, "SupplierCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["GrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AcceptedQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejQty"].ToString();
                                flxGrdRej[i, 12] = (Convert.ToDouble(dt.Rows[j]["OrdQty"]) - Convert.ToDouble(dt.Rows[j]["GRNQty"])).ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }
                else
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock("", "", TxtSuppCode.Text, TxtLocCode.Text, "SCCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["SCGrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AccptQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejctQty"].ToString();
                                flxGrdRej[i, 12] = dt.Rows[j]["ReworkQty"].ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }

                if (CmbReportType.Text == "Supplier")
                {

                    if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock("", TxtItemCode.Text, "", TxtLocCode.Text, "ItemCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["GrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AcceptedQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejQty"].ToString();
                                flxGrdRej[i, 12] = (Convert.ToDouble(dt.Rows[j]["OrdQty"]) - Convert.ToDouble(dt.Rows[j]["GRNQty"])).ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }
                else
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text == "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock("", TxtItemCode.Text, "", TxtLocCode.Text, "ItemCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["SCGrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AccptQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejctQty"].ToString();
                                flxGrdRej[i, 12] = dt.Rows[j]["ReworkQty"].ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }

                if (CmbReportType.Text == "Supplier")
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, "", TxtSuppCode.Text, TxtLocCode.Text, "PoNoandSupCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["GrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AcceptedQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejQty"].ToString();
                                flxGrdRej[i, 12] = (Convert.ToDouble(dt.Rows[j]["OrdQty"]) - Convert.ToDouble(dt.Rows[j]["GRNQty"])).ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }
                else
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, "", TxtSuppCode.Text, TxtLocCode.Text, "SCPoNoandSCSupCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["SCGrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AccptQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejctQty"].ToString();
                                flxGrdRej[i, 12] = dt.Rows[j]["ReworkQty"].ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }

                if (CmbReportType.Text == "Supplier")
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text == "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, TxtItemCode.Text, "", TxtLocCode.Text, "PoNoandItemcode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["GrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AcceptedQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejQty"].ToString();
                                flxGrdRej[i, 12] = (Convert.ToDouble(dt.Rows[j]["OrdQty"]) - Convert.ToDouble(dt.Rows[j]["GRNQty"])).ToString();
                                j++;
                            }

                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }
                else
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtItemCode.Text != "" && TxtSuppCode.Text == "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, TxtItemCode.Text, "", TxtLocCode.Text, "SCPoNoandSCItemcode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["SCGrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AccptQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejctQty"].ToString();
                                flxGrdRej[i, 12] = dt.Rows[j]["ReworkQty"].ToString();
                                j++;
                            }

                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }

                if (CmbReportType.Text == "Supplier")
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, TxtItemCode.Text, TxtSuppCode.Text, TxtLocCode.Text, "PoNoandSuppCodeandItemCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["GrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AcceptedQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejQty"].ToString();
                                flxGrdRej[i, 12] = (Convert.ToDouble(dt.Rows[j]["OrdQty"]) - Convert.ToDouble(dt.Rows[j]["GRNQty"])).ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }
                else
                {
                    if (TxtLocCode.Text != "" && TxtPONo.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
                    {

                        int j = 0;
                        dt = BL.SelectSupPendingStock(TxtPONo.Text, TxtItemCode.Text, TxtSuppCode.Text, TxtLocCode.Text, "SCPoNoandSCSuppCodeandSCItemCode");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 1; i <= dt.Rows.Count; i++)
                            {
                                flxGrdRej.Rows.Add();
                                flxGrdRej[i, 1] = dt.Rows[j]["PoNo"].ToString();
                                flxGrdRej[i, 2] = dt.Rows[j]["SCGrnNo"].ToString();
                                flxGrdRej[i, 3] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                                flxGrdRej[i, 4] = dt.Rows[j]["ItemCode"].ToString();
                                flxGrdRej[i, 5] = dt.Rows[j]["ItemName"].ToString();
                                flxGrdRej[i, 6] = dt.Rows[j]["OrdQty"].ToString();
                                flxGrdRej[i, 7] = dt.Rows[j]["GRNQty"].ToString();
                                flxGrdRej[i, 10] = dt.Rows[j]["AccptQty"].ToString();
                                flxGrdRej[i, 11] = dt.Rows[j]["RejctQty"].ToString();
                                flxGrdRej[i, 12] = dt.Rows[j]["ReworkQty"].ToString();
                                j++;
                            }
                        }
                        SW.SWRowHeaderNocomp(flxGrdRej);
                    }
                }
            }
            else
            {
                 if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }
                 if (CmbReportType.Text == "Supplier")
                 {


                     FlexMatReqVsIssue.Cols = 11;
                     FlexMatReqVsIssue.Rows = 1;
                     DataTable dt = new DataTable();
                     dt = BL.SelectScheduleSupPendingStock(TxtPONo.Text, TxtItemCode.Text, TxtSuppCode.Text, TxtLocCode.Text, "btnProcess", TxtSchedule.Text, "", "", Cmbmonth.Text);
                     // DS = BL.SelectMatReqVsIssueDS(TxtMatReqno.Text, TxtMatIssNo.Text, TxtProdCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess", CmbType.Text, TxtJobCardNo.Text, txtItemCodeWip.Text, TxtLocationCode.Text);
                     if (dt.Rows.Count > 0)
                     {
                         FlexMatReqVsIssue[0, 0] = "Po No";
                         FlexMatReqVsIssue[0, 1] = "Schedule No";
                         FlexMatReqVsIssue[0, 2] = "Schedule Month";
                         //FlexMatReqVsIssue[0, 3] = "Grn No";
                         FlexMatReqVsIssue[0, 3] = "Item Code";
                         FlexMatReqVsIssue[0, 4] = "Item Name";
                         FlexMatReqVsIssue[0, 5] = "Customer Part No";
                         FlexMatReqVsIssue[0, 6] = "Supplier Name";
                         FlexMatReqVsIssue[0, 7] = "Schedule Qty";
                         FlexMatReqVsIssue[0, 8] = "Grn Qty";
                         FlexMatReqVsIssue[0, 9] = "Pending Qty";
                         FlexMatReqVsIssue[0, 10] = "Delivery Performance";
                         for (int i = 0; i < dt.Rows.Count; i++)
                         {
                             FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;

                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 0] = dt.Rows[i]["PoNo"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 1] = dt.Rows[i]["SchlNo"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 2] = dt.Rows[i]["ScheduleMonth"].ToString();
                             //FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = dt.Rows[i]["GrnNo"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 4] = dt.Rows[i]["ItemName"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 6] = dt.Rows[i]["PartyName"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] = dt.Rows[i]["ScheduleQty"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 8] = dt.Rows[i]["GRNQty"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 9] = (Convert.ToDouble(dt.Rows[i]["ScheduleQty"]) - Convert.ToDouble(dt.Rows[i]["GRNQty"])).ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 10] = dt.Rows[i]["DeliveryPerformance"].ToString();
                         }
                         FlexMatReqVsIssue.AutoSizeCols();
                     }

                 }
                 else
                 {


                     FlexMatReqVsIssue.Cols = 11;
                     FlexMatReqVsIssue.Rows = 1;
                     DataTable dt = new DataTable();
                     dt = BL.SelectScheduleSupPendingStock(TxtPONo.Text, TxtItemCode.Text, TxtSuppCode.Text, TxtLocCode.Text, "btnSCProcess", TxtSchedule.Text, "", "", Cmbmonth.Text);
                     // DS = BL.SelectMatReqVsIssueDS(TxtMatReqno.Text, TxtMatIssNo.Text, TxtProdCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess", CmbType.Text, TxtJobCardNo.Text, txtItemCodeWip.Text, TxtLocationCode.Text);
                     if (dt.Rows.Count > 0)
                     {
                         FlexMatReqVsIssue[0, 0] = "Po No";
                         FlexMatReqVsIssue[0, 1] = "Schedule No";
                         FlexMatReqVsIssue[0, 2] = "Schedule Month";
                        // FlexMatReqVsIssue[0, 3] = "SC Grn No";
                         FlexMatReqVsIssue[0, 3] = "Item Code";
                         FlexMatReqVsIssue[0, 4] = "Item Name";
                         FlexMatReqVsIssue[0, 5] = "Customer Part No";
                         FlexMatReqVsIssue[0, 6] = "Sc Name";
                         FlexMatReqVsIssue[0, 7] = "Schedule Qty";
                         FlexMatReqVsIssue[0, 8] = "SC Grn Qty";
                         FlexMatReqVsIssue[0, 9] = "Pending Qty";
                         FlexMatReqVsIssue[0, 10] = "Delivery Performance";
                         for (int i = 0; i < dt.Rows.Count; i++)
                         {
                             FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;

                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 0] = dt.Rows[i]["PoNo"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 1] = dt.Rows[i]["ScheduleNo"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 2] = dt.Rows[i]["SchMonth"].ToString();
                             //FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = dt.Rows[i]["SCGrnNo"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = dt.Rows[i]["ProdCode"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 4] = dt.Rows[i]["ProdName"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ProdCode"].ToString());
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 6] = dt.Rows[i]["PartyName"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] = dt.Rows[i]["SchQty"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 8] = dt.Rows[i]["RecvQty"].ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 9] = (Convert.ToDouble(dt.Rows[i]["SchQty"]) - Convert.ToDouble(dt.Rows[i]["RecvQty"])).ToString();
                             FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 10] = dt.Rows[i]["DeliveryPerformance"].ToString();
                         }
                         FlexMatReqVsIssue.AutoSizeCols();

                     }
                 }
            }
        }
           
        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("InspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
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
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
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
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if (CmbReportType.Text == "")
                {
                    MessageBox.Show("Select The Report Type", SW.strCompanyName);
                    CmbReportType.Focus();
                }

                else
                {
                    Callsearch("InspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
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
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;

                    TxtSuppCode.Clear();
                    TxtSuppName.Clear();
                    TxtInspNo.Clear();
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
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtInspNo.Clear();
                TxtSuppName.Clear();
                TxtSuppCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtPONo.Clear();
            TxtInspNo.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSuppCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            CmbReportType.Text = "";
            GrdRejStock.Rows.Clear();
            flxGrdRej.Rows.Count = 1;
            CmbExport.Text = "Excel";
            TxtSchedule.Clear();
            Cmbmonth.SelectedIndex = -1;
            FlexMatReqVsIssue.Rows = 1;
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CmbReportType.Focus();
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReportType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbReportType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbReportType_TextChanged(object sender, EventArgs e)
        {

            if (CmbReportType.Text == "Supplier")
            {
                
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtPONo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                LblSCName.Visible = false;
                LblSupplierCode.Visible = true;
                flxGrdRej.Rows.Count = 1;
            }
            if (CmbReportType.Text == "SubContractor")
            {
                
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtPONo.Clear();
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
                LblSCName.Visible = true;
                LblSupplierCode.Visible = false;
                flxGrdRej.Rows.Count = 1;
            }
            if (CmbReportType.Text == "")
            {
                LblSCName.Visible = false;
                flxGrdRej.Rows.Count = 1;
            }
        }

        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtInspNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPONo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    Callsearch("PONo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPONo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPONo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PONo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtPONo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPONo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PONo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                TxtPONo.Clear();
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPONo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPONo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flxGrdRej_EnterCell(object sender, EventArgs e)
        {
            
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                flxGrdRej.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
          
        }

        private void ChkSchedule_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSchedule.Checked == true)
            {
                TxtSchedule.Visible = true;
                label2.Visible = true;
                label1.Visible = true;
                FlexMatReqVsIssue.Visible = true;
                flxGrdRej.Visible = false;
                Cmbmonth.Visible = true;
                LblSchMonth.Visible = true;

            }
        }

        private void TxtSchedule_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    Callsearch("ScheduleNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ScheduleNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ScheduleNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GrnPend");
                    FrmV.Show(this);
                    e.Handled = true;

                }
               
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchedule_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void TxtSchedule_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
        }

        
    }
}



            
      